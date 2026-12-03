/**
 * MCP Server implementation for Microsoft Teams.
 * Exposes tools and resources for searching, messaging, calendar, files, and more.
 */

import { createRequire } from 'module';
import { Server } from '@modelcontextprotocol/sdk/server/index.js';

const require = createRequire(import.meta.url);
const pkg = require('../package.json') as { version: string };
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import {
  CallToolRequestSchema,
  ListToolsRequestSchema,
  ListResourcesRequestSchema,
  ReadResourceRequestSchema,
} from '@modelcontextprotocol/sdk/types.js';

// Auth modules
import {
  SessionChangedError,
  assertSessionCurrent,
  hasSessionState,
  isSessionLikelyExpired,
  withCurrentSession,
  withSessionKeyring,
} from './auth/session-store.js';
import { KeyStoreError } from './auth/key-store.js';
import { getUserProfile } from './auth/token-extractor.js';
import { getAuthCapabilities } from './tools/auth-tools.js';
import { refreshTokensViaBrowser } from './auth/token-refresh.js';

// API modules
import { getFavorites } from './api/csa-api.js';

// Tool registry
import { getToolDefinitions, invokeTool, isReadOnlyToolCall, prepareToolCall } from './tools/registry.js';

// Types
import { ErrorCode, createError, type McpError } from './types/errors.js';
import * as log from './utils/logger.js';

// ─────────────────────────────────────────────────────────────────────────────
// MCP Server Class
// ─────────────────────────────────────────────────────────────────────────────

/**
 * MCP Server for Teams integration.
 */
export class TeamsServer {
  // ───────────────────────────────────────────────────────────────────────────
  // Response Formatting
  // ───────────────────────────────────────────────────────────────────────────

  /**
   * Returns a standard MCP error response.
   */
  private formatError(error: McpError) {
    return {
      content: [
        {
          type: 'text' as const,
          text: JSON.stringify({
            success: false,
            error: error.message,
            errorCode: error.code,
            retryable: error.retryable,
            retryAfterMs: error.retryAfterMs,
            suggestions: error.suggestions,
          }, null, 2),
        },
      ],
      isError: true,
    };
  }

  /**
   * Returns a standard MCP success response.
   */
  private formatSuccess(data: Record<string, unknown>) {
    return {
      content: [
        {
          type: 'text' as const,
          text: JSON.stringify({ success: true, ...data }, null, 2),
        },
      ],
    };
  }

  // ───────────────────────────────────────────────────────────────────────────
  // Auto-Login on Auth Failure
  // ───────────────────────────────────────────────────────────────────────────

  /** Auth tool names that should not trigger auto-login retry. */
  private static readonly AUTH_TOOL_NAMES: Record<string, true> = {
    m365_login: true,
    m365_status: true,
  };

  private sessionChanged() {
    return this.formatError(createError(
      ErrorCode.AUTH_INTERACTION_REQUIRED,
      'The Teams session changed during this call. Check the active account and whether the operation completed before trying again.',
      { retryable: false, suggestions: ['Read teams://me/profile to verify the active account'] },
    ));
  }

  // ───────────────────────────────────────────────────────────────────────────
  // Server Creation
  // ───────────────────────────────────────────────────────────────────────────

  /**
   * Creates and configures the MCP server.
   */
  async createServer(): Promise<Server> {
    const server = new Server(
      {
        name: 'teams-mcp',
        version: pkg.version,
      },
      {
        capabilities: {
          tools: {},
          resources: {},
        },
      }
    );

    // Handle resource listing
    server.setRequestHandler(ListResourcesRequestSchema, async () => {
      return {
        resources: [
          {
            uri: 'teams://me/profile',
            name: 'Current User Profile',
            description: 'The authenticated user\'s Teams profile including email and display name',
            mimeType: 'application/json',
          },
          {
            uri: 'teams://me/favorites',
            name: 'Pinned Conversations',
            description: 'The user\'s favourite/pinned Teams conversations',
            mimeType: 'application/json',
          },
          {
            uri: 'teams://status',
            name: 'Authentication Status',
            description: 'Current authentication status for all Teams APIs',
            mimeType: 'application/json',
          },
        ],
      };
    });

    // Handle resource reading
    server.setRequestHandler(ReadResourceRequestSchema, async (request, { signal }) => {
      const { uri } = request.params;

      switch (uri) {
        case 'teams://me/profile': return withSessionKeyring(() => {
          const profile = getUserProfile();
          return {
            contents: [
              {
                uri,
                mimeType: 'application/json',
                text: JSON.stringify(profile ?? { error: 'No valid session' }, null, 2),
              },
            ],
          };
        }, 'read', signal);

        case 'teams://me/favorites': return withSessionKeyring(async () => {
          const result = await withCurrentSession(async () => {
            const favorites = await getFavorites();
            assertSessionCurrent();
            return favorites;
          });
          return {
            contents: [
              {
                uri,
                mimeType: 'application/json',
                text: JSON.stringify(
                  result.ok ? result.value.favorites : { error: result.error.message },
                  null,
                  2
                ),
              },
            ],
          };
        }, 'read', signal);

        case 'teams://status': return withSessionKeyring(() => {
          const status = {
            ...getAuthCapabilities(),
            session: {
              exists: hasSessionState(),
              likelyExpired: isSessionLikelyExpired(),
            },
          };

          return {
            contents: [
              {
                uri,
                mimeType: 'application/json',
                text: JSON.stringify(status, null, 2),
              },
            ],
          };
        }, 'read', signal);

        default:
          throw new Error(`Unknown resource: ${uri}`);
      }
    });

    // Handle tool listing
    server.setRequestHandler(ListToolsRequestSchema, async () => {
      return { tools: getToolDefinitions() };
    });

    // Handle tool calls (with auto-login retry for auth errors)
    server.setRequestHandler(CallToolRequestSchema, async (request, { signal }) => {
      const { name, arguments: args = {} } = request.params;

      try {
        const call = prepareToolCall(name, args);
        if (!call.success) return this.formatError(call.error);
        const isAuthTool = Object.hasOwn(TeamsServer.AUTH_TOOL_NAMES, name);
        const execute = async (identity: string | null) => {
          const result = await call.invoke(signal);
          const readOnly = isReadOnlyToolCall(name, args);
          if (result.success) {
            if (readOnly) assertSessionCurrent();
            return this.formatSuccess(result.data);
          }

          const isAuthError = result.error.code === ErrorCode.AUTH_REQUIRED || result.error.code === ErrorCode.AUTH_EXPIRED;
          if (isAuthTool || !isAuthError || signal.aborted) return this.formatError(result.error);
          assertSessionCurrent();
          log.warn('auto-login', `Tool '${name}' returned ${result.error.code}, attempting automatic re-authentication...`);
          const refresh = await refreshTokensViaBrowser();
          assertSessionCurrent();
          if (signal.aborted) return this.formatError(result.error);
          if (refresh.ok) {
            // Never replay an invocation that did not initiate under a known account.
            if (identity === null) return this.sessionChanged();
            log.info('auto-login', 'Re-authentication succeeded, retrying tool...');
            const retry = await invokeTool(name, args, signal);
            if (retry.success) {
              if (readOnly) assertSessionCurrent();
              return this.formatSuccess(retry.data);
            }
            log.error('auto-login', `Retry failed after successful re-authentication: ${retry.error.message}`);
            return this.formatError(retry.error);
          }

          log.error('auto-login', refresh.error.message);
          return this.formatError({
            ...result.error,
            message: `${result.error.message} Automatic re-authentication failed: ${refresh.error.message}`,
          });
        };
        return await (isAuthTool ? execute(null) : withSessionKeyring(
          () => withCurrentSession(({ identity }) => execute(identity)), 'read', signal,
        ));
      } catch (error) {
        if (error instanceof SessionChangedError) return this.sessionChanged();
        const message = error instanceof Error ? error.message : String(error);

        return this.formatError(createError(
          ErrorCode.UNKNOWN,
          message,
          { retryable: false, suggestions: error instanceof KeyStoreError ? [] : undefined }
        ));
      }
    });

    return server;
  }
}

// ─────────────────────────────────────────────────────────────────────────────
// Exports
// ─────────────────────────────────────────────────────────────────────────────

/**
 * Creates and runs the MCP server.
 * Exported for backward compatibility.
 */
export async function createServer(): Promise<Server> {
  const teamsServer = new TeamsServer();
  return teamsServer.createServer();
}

/**
 * Runs the server with stdio transport.
 */
export async function runServer(): Promise<void> {
  const teamsServer = new TeamsServer();
  const server = await teamsServer.createServer();
  const transport = new StdioServerTransport();

  await server.connect(transport);

  process.on('SIGINT', () => process.exit(0));
  process.on('SIGTERM', () => process.exit(0));
}
