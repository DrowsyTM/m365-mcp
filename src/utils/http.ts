/**
 * HTTP utilities with retry, timeout, and error handling.
 */

import { 
  ErrorCode, 
  createError, 
  classifyHttpError, 
  extractRetryAfter,
  type McpError,
} from '../types/errors.js';
import { type Err, type Ok, ok, err } from '../types/result.js';
import { assertSessionCurrent } from '../auth/session-store.js';

/** Options for HTTP requests. */
export interface HttpOptions extends Omit<RequestInit, 'signal'> {
  /** Timeout in milliseconds (default: 30000). */
  timeoutMs?: number;
  /** Maximum total attempts, including the initial request (default: 3). */
  maxRetries?: number;
  /** Allow retrying a read-only POST if a successful response body stalls. */
  readOnly?: boolean;
  /** Base delay for exponential backoff in ms (default: 1000). */
  retryBaseDelayMs?: number;
  /** Maximum delay between retries in ms (default: 10000). */
  retryMaxDelayMs?: number;
}

/** Successful HTTP response. */
export interface HttpResponse<T = unknown> {
  status: number;
  headers: Headers;
  data: T;
}

type ResponseMetadata = Pick<Response, 'status' | 'headers'>;
type HttpResult<T> = Ok<HttpResponse<T>> | (Err & { response?: ResponseMetadata });

/** Rate limit state tracking. */
let rateLimitedUntil: number | null = null;

/**
 * Makes an HTTP request with timeout, retry, and error handling.
 */
export async function httpRequest<T = unknown>(
  url: string,
  options: HttpOptions = {}
): Promise<HttpResult<T>> {
  const {
    timeoutMs = 30000,
    maxRetries = 3,
    retryBaseDelayMs = 1000,
    retryMaxDelayMs = 10000,
    readOnly,
    ...fetchOptions
  } = options;
  const method = fetchOptions.method?.toUpperCase() ?? 'GET';
  const replayAfterAcknowledgment = readOnly === true || method === 'GET' || method === 'HEAD' || method === 'OPTIONS';

  // Check rate limit state
  if (rateLimitedUntil && Date.now() < rateLimitedUntil) {
    const waitMs = rateLimitedUntil - Date.now();
    return err(createError(
      ErrorCode.RATE_LIMITED,
      `Rate limited. Retry after ${Math.ceil(waitMs / 1000)}s`,
      { retryable: true, retryAfterMs: waitMs }
    ));
  }

  let lastError: McpError | null = null;

  for (let attempt = 1; attempt <= maxRetries; attempt++) {
    assertSessionCurrent();
    try {
      const result = await fetchWithTimeout<T>(url, fetchOptions, timeoutMs, replayAfterAcknowledgment);
      
      if (result.ok) {
        return result;
      }

      lastError = result.error;

      // Handle rate limiting
      if (result.error.code === ErrorCode.RATE_LIMITED && result.error.retryAfterMs) {
        rateLimitedUntil = Date.now() + result.error.retryAfterMs;
        return result;
      }

      // Don't retry non-retryable errors
      if (!result.error.retryable) {
        return result;
      }

      // Don't retry on last attempt
      if (attempt === maxRetries) {
        return result;
      }

      // Calculate backoff delay with jitter to avoid thundering herd
      const baseDelay = Math.min(
        retryBaseDelayMs * Math.pow(2, attempt - 1),
        retryMaxDelayMs
      );
      const delay = baseDelay * (0.5 + Math.random() * 0.5);
      
      await sleep(delay);
      
    } catch (error) {
      // Unexpected errors
      lastError = createError(
        ErrorCode.UNKNOWN,
        error instanceof Error ? error.message : String(error),
        { retryable: false }
      );
      
      if (attempt === maxRetries) {
        return err(lastError);
      }
    }
  }

  return err(lastError ?? createError(ErrorCode.UNKNOWN, 'Request failed'));
}

/**
 * Makes a single fetch request with timeout.
 */
async function fetchWithTimeout<T>(
  url: string,
  options: RequestInit,
  timeoutMs: number,
  replayAfterAcknowledgment: boolean,
): Promise<HttpResult<T>> {
  const controller = new AbortController();
  const timeoutId = setTimeout(() => controller.abort(), timeoutMs);
  let response: Response | undefined;

  try {
    response = await fetch(url, {
      ...options,
      signal: controller.signal,
    });

    const text = await response.text();
    if (!response.ok) return httpFailure(response, text);

    // Parse JSON response
    const contentType = response.headers.get('content-type') || '';
    const data = (contentType.includes('application/json') ? (text ? JSON.parse(text) : {}) : text) as T;

    return ok({
      status: response.status,
      headers: response.headers,
      data,
    });

  } catch (error) {
    const timeout = controller.signal.aborted || (error instanceof Error && error.name === 'AbortError');
    const timeoutMessage = `Response timed out after ${timeoutMs}ms`;
    // Definitive client rejections keep their status even if the body stalls.
    if (response && !response.ok &&
        (!timeout || (response.status >= 400 && response.status < 500 && response.status !== 408))) {
      return httpFailure(response, timeout ? timeoutMessage : undefined);
    }

    const metadata = response && { status: response.status, headers: response.headers };
    const acknowledgedWrite = response?.ok && !replayAfterAcknowledgment;
    if (timeout) {
      return {
        ok: false,
        response: metadata,
        error: createError(
          ErrorCode.TIMEOUT,
          acknowledgedWrite
            ? 'The service acknowledged the request, but the response body timed out. Check the result before trying again.'
            : timeoutMessage,
          acknowledgedWrite
            ? { retryable: false, suggestions: ['Check Teams for the result before trying again'] }
            : {},
        ),
      };
    }

    if (error instanceof Error && (
      error.message.includes('ECONNRESET') ||
      error.message.includes('ETIMEDOUT') ||
      error.message.includes('ENOTFOUND')
    )) {
      return {
        ok: false,
        response: metadata,
        error: createError(
          ErrorCode.NETWORK_ERROR,
          acknowledgedWrite ? 'The service acknowledged the request, but the response body could not be read.' : error.message,
          acknowledgedWrite ? { retryable: false, suggestions: ['Check Teams for the result before trying again'] } : {},
        ),
      };
    }

    return {
      ok: false,
      response: metadata,
      error: createError(
        ErrorCode.UNKNOWN,
        error instanceof Error ? error.message : String(error),
        { retryable: false },
      ),
    };
  } finally {
    clearTimeout(timeoutId);
  }
}

function httpFailure(response: Response, text = ''): HttpResult<never> {
  return {
    ok: false,
    response: { status: response.status, headers: response.headers },
    error: createError(
      classifyHttpError(response.status, text),
      `HTTP ${response.status}: ${text || response.statusText}`,
      { retryAfterMs: extractRetryAfter(response.headers) }
    ),
  };
}

/**
 * Sleep for a specified duration.
 */
function sleep(ms: number): Promise<void> {
  return new Promise(resolve => setTimeout(resolve, ms));
}

/**
 * Clears the rate limit state (for testing).
 */
export function clearRateLimitState(): void {
  rateLimitedUntil = null;
}
