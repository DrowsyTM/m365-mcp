/**
 * Transcript API client for meeting transcript operations.
 * 
 * Uses Substrate WorkingSetFiles API to fetch meeting transcripts.
 * The transcript is embedded as JSON in the WorkingSetFiles response,
 * using the same Substrate token already used for search.
 * 
 * Flow: threadId → Substrate WorkingSetFiles (filter by MeetingThreadId) → parse TranscriptJson
 */

import { httpRequest } from '../utils/http.js';
import { type Result, ok, err } from '../types/result.js';
import type { RawTranscriptItem } from '../types/api-responses.js';
import { ErrorCode, createError } from '../types/errors.js';
import { requireMessageAuth, requireSubstrateTokenAsync } from '../utils/auth-guards.js';
import { formatTranscriptText, parseVttTranscript, type TranscriptEntry } from '../utils/parsers.js';
import { getThreadMessages } from './chatsvc-messaging.js';
import { MAX_THREAD_LIMIT, TRANSCRIPT_START_TOLERANCE_MINUTES } from '../constants.js';

// ─────────────────────────────────────────────────────────────────────────────
// Types
// ─────────────────────────────────────────────────────────────────────────────

/** Result of fetching a transcript. */
export interface TranscriptResult {
  /** Meeting title from the recording metadata. */
  meetingTitle?: string;
  /** Meeting thread ID used for the lookup. */
  threadId: string;
  /** When the recording started. */
  recordingStartTime?: string;
  /** When the recording ended. */
  recordingEndTime?: string;
  /** Parsed transcript entries with timestamps and speakers. */
  entries: TranscriptEntry[];
  /** Formatted readable transcript text. */
  formattedText: string;
  /** Number of transcript entries. */
  entryCount: number;
  /** List of unique speakers in the transcript. */
  speakers: string[];
}

interface OccurrenceRequest {
  startTime: number;
  dateOnly: boolean;
  subMillisecondDigits: string;
}

// ─────────────────────────────────────────────────────────────────────────────
// Constants
// ─────────────────────────────────────────────────────────────────────────────

/** Substrate WorkingSetFiles endpoint for finding meeting recordings + transcripts. */
const WORKING_SET_FILES_URL = 'https://substrate.office.com/api/beta/me/WorkingSetFiles/';

/** Dedicated Teams async media gateway, including its regional subdomains. */
const TRANSCRIPT_MEDIA_HOST = 'asyncgw.teams.microsoft.com';

// Recurring meetings share a chat. Its message timestamps are not recording metadata.
const UNVERIFIED_CHAT_OCCURRENCE =
  'No verified transcript for the requested occurrence: meeting chat links do not identify the recording occurrence.';

const UTC_DAY_MS = 24 * 60 * 60 * 1000;
const START_TOLERANCE_MS = TRANSCRIPT_START_TOLERANCE_MINUTES * 60 * 1000;
const ISO_CALENDAR_DATE = /^(?:\d{4}|[+-]\d{6})-\d{2}-\d{2}$/;
const ISO_OFFSET_TIMESTAMP = /^((?:\d{4}|[+-]\d{6})-\d{2}-\d{2})T\d{2}:\d{2}(?::\d{2}(?:\.\d+)?)?(?:Z|[+-]\d{2}:?\d{2})$/i;

/** Fields to select from WorkingSetFiles. */
const WORKING_SET_SELECT = [
  'SharePointItem',
  'Visualization',
  'ItemProperties/Default/MeetingCallId',
  'ItemProperties/Default/DriveId',
  'ItemProperties/Default/RecordingStartDateTime',
  'ItemProperties/Default/RecordingEndDateTime',
  'ItemProperties/Default/TranscriptJson',
  'ItemProperties/Default/DocumentLink',
].join(',');

// ─────────────────────────────────────────────────────────────────────────────
// API Functions
// ─────────────────────────────────────────────────────────────────────────────

/**
 * Gets the transcript for a meeting by its thread ID.
 * 
 * Uses Substrate WorkingSetFiles to find the recording associated with the
 * meeting thread, then extracts the embedded TranscriptJson.
 * 
 * @param threadId - The meeting thread ID (e.g., "19:meeting_xxx@thread.v2")
 * @param meetingDate - ISO UTC date or offset-bearing timestamp to match indexed recording starts; disables chat fallback
 * @returns Parsed transcript with entries and formatted text
 */
export async function getTranscriptContent(
  threadId: string,
  meetingDate?: string
): Promise<Result<TranscriptResult>> {
  let occurrence: OccurrenceRequest | undefined;
  if (meetingDate !== undefined) {
    const input = meetingDate.trim();
    const dateOnly = ISO_CALENDAR_DATE.test(input);
    const startTime = dateOnly ? parseCalendarDay(input) : parseOffsetTimestamp(input);
    if (!Number.isFinite(startTime)) {
      return err(createError(ErrorCode.INVALID_INPUT, 'meetingDate must be an ISO date or a timestamp with Z or a UTC offset.'));
    }
    occurrence = {
      startTime,
      dateOnly,
      subMillisecondDigits: dateOnly ? '' : getSubMillisecondDigits(input),
    };
  }

  const authResult = await requireSubstrateTokenAsync();
  if (!authResult.ok) return authResult;
  const token = authResult.value;

  // File creation can lag the recording start and hide other occurrences.
  const filter = `ItemProperties/Default/MeetingThreadId eq '${threadId}'`;
  const url = `${WORKING_SET_FILES_URL}?$filter=${encodeURIComponent(filter)}&$orderby=${encodeURIComponent('FileCreatedTime desc')}&$select=${encodeURIComponent(WORKING_SET_SELECT)}`;

  const response = await httpRequest<{ value?: unknown; '@odata.nextLink'?: string }>(
    url,
    {
      method: 'GET',
      headers: {
        'Authorization': `Bearer ${token}`,
        'Accept': 'application/json',
        'Content-Type': 'application/json',
        'Prefer': 'substrate.flexibleschema,outlook.data-source="Substrate",exchange.behavior="SubstrateFiles"',
      },
    }
  );

  if (!response.ok) {
    const { code } = response.error;
    if (code !== ErrorCode.AUTH_REQUIRED && code !== ErrorCode.AUTH_EXPIRED) return response;
    if (meetingDate !== undefined) {
      if (code === ErrorCode.AUTH_EXPIRED) {
        return err({
          ...response.error,
          message: `Recording index credentials expired. ${UNVERIFIED_CHAT_OCCURRENCE}`,
        });
      }
      return err(createError(ErrorCode.ACCESS_DENIED, `Recording index access denied. ${UNVERIFIED_CHAT_OCCURRENCE}`));
    }

    // WorkingSetFiles and the meeting chat use different credentials.
    const fromChat = await getTranscriptFromMeetingChat(threadId);
    if (fromChat) return fromChat;
    if (code === ErrorCode.AUTH_EXPIRED) return response;

    return err(createError(
      ErrorCode.ACCESS_DENIED,
      'WorkingSetFiles denied access, and the meeting chat did not contain a transcript link.',
    ));
  }

  if (occurrence && response.value.data?.['@odata.nextLink']) {
    return err(createError(ErrorCode.NOT_FOUND, 'The recording index is incomplete; a unique recording start could not be verified.', {
      suggestions: ['Open the requested occurrence in Teams to find its transcript'],
    }));
  }

  const rawItems = response.value.data?.value;
  if (rawItems != null && !Array.isArray(rawItems)) {
    const message = 'The recording index returned an invalid recording list.';
    return occurrence
      ? err(createError(ErrorCode.NOT_FOUND, `${message} ${UNVERIFIED_CHAT_OCCURRENCE}`))
      : err(createError(ErrorCode.API_ERROR, message, { retryable: false }));
  }
  const items: readonly RawTranscriptItem[] | null | undefined = rawItems;

  if (!items || items.length === 0) {
    if (meetingDate !== undefined) {
      return err(createError(ErrorCode.NOT_FOUND, `The recording index returned no recordings. ${UNVERIFIED_CHAT_OCCURRENCE}`));
    }

    // WorkingSetFiles only indexes recordings in the user's own working set; a recording
    // stored in another organiser's OneDrive is reachable via the meeting chat instead.
    const fromChat = await getTranscriptFromMeetingChat(threadId);
    if (fromChat) return fromChat;
    return err(createError(
      ErrorCode.NOT_FOUND,
      'No recording found for this meeting. Transcription may not have been enabled, or the recording has not finished processing.',
      { suggestions: [
        'Check that transcription/recording was enabled during the meeting',
        'Wait a few minutes if the meeting just ended',
        'The meeting organiser must have recording enabled',
      ] }
    ));
  }

  let item = items[0];
  if (occurrence) {
    const selection = selectIndexedOccurrence(items, occurrence);
    if (!selection.ok) return selection;
    item = selection.value;
  }
  const props = item?.ItemProperties?.Default;
  const viz = item?.Visualization;

  // Extract TranscriptJson
  const transcriptJsonStr = props?.TranscriptJson;
  if (!transcriptJsonStr) {
    return err(createError(
      ErrorCode.NOT_FOUND,
      'Recording found but no transcript available. Transcription may not have been enabled for this meeting.',
      { suggestions: ['Check that transcription was enabled during the meeting'] }
    ));
  }

  // Parse the transcript JSON
  let transcriptData: { entries?: Array<Record<string, unknown>> };
  try {
    transcriptData = JSON.parse(transcriptJsonStr);
  } catch (parseError) {
    return err(createError(
      ErrorCode.UNKNOWN,
      `Failed to parse transcript data: ${parseError instanceof Error ? parseError.message : 'unknown error'}`,
    ));
  }

  const rawEntries = transcriptData.entries || [];
  if (rawEntries.length === 0) {
    return err(createError(
      ErrorCode.NOT_FOUND,
      'Transcript is empty — no speech was detected during the meeting.',
    ));
  }

  // Map to TranscriptEntry format
  // Substrate returns timestamps with microsecond precision (extra 4 trailing zeros) — normalise to milliseconds
  const entries: TranscriptEntry[] = rawEntries.map(e => ({
    startTime: (e.startOffset as string || '').replace(/0{4}$/, ''),
    endTime: (e.endOffset as string || '').replace(/0{4}$/, ''),
    speaker: e.speakerDisplayName as string || '',
    text: e.text as string || '',
  }));

  return ok(buildTranscriptResult(threadId, entries, {
    meetingTitle: viz?.Title,
    recordingStartTime: props?.RecordingStartDateTime as string | undefined,
    recordingEndTime: props?.RecordingEndDateTime as string | undefined,
  }));
}

function parseCalendarDay(day: string): number {
  // Date.parse can silently normalize dates such as February 30 into March.
  const midnight = new Date(`${day}T00:00:00Z`);
  return midnight.getUTCDate() === Number(day.slice(-2)) ? midnight.getTime() : NaN;
}

function parseOffsetTimestamp(timestamp: string): number {
  const day = ISO_OFFSET_TIMESTAMP.exec(timestamp)?.[1];
  return day && Number.isFinite(parseCalendarDay(day)) ? Date.parse(timestamp) : NaN;
}

function getSubMillisecondDigits(start: string): string {
  // Date.parse truncates after milliseconds; retain the remaining digits for exact and boundary comparisons.
  return /[T ]\d{2}:\d{2}:\d{2}\.\d{3}(\d+)/i.exec(start)?.[1].replace(/0+$/, '') ?? '';
}

function selectIndexedOccurrence(
  items: readonly RawTranscriptItem[],
  { startTime, dateOnly, subMillisecondDigits }: OccurrenceRequest,
): Result<RawTranscriptItem> {
  let exact: RawTranscriptItem | undefined;
  let match: RawTranscriptItem | undefined;
  let matches = 0;
  for (const item of items) {
    const start = item?.ItemProperties?.Default?.RecordingStartDateTime;
    const indexedStart = typeof start === 'string' ? parseOffsetTimestamp(start) : NaN;
    if (typeof start !== 'string' || !Number.isFinite(indexedStart)) {
      // An unverified row could be another match, so uniqueness cannot be established.
      return err(createError(ErrorCode.NOT_FOUND, `A recording has no verifiable start timestamp. ${UNVERIFIED_CHAT_OCCURRENCE}`));
    }

    const delta = indexedStart - startTime;
    if (dateOnly) {
      if (delta < 0 || delta >= UTC_DAY_MS) continue;
    } else {
      const distance = Math.abs(delta);
      if (distance > START_TOLERANCE_MS) continue;
      if (distance === 0 || distance === START_TOLERANCE_MS) {
        // Compare fractional digits lexically after stripping trailing zeros.
        const digits = getSubMillisecondDigits(start);
        if (delta === 0 && digits === subMillisecondDigits) {
          if (exact) {
            return err(createError(ErrorCode.NOT_FOUND, 'Multiple indexed recordings have the exact requested start timestamp.'));
          }
          exact = item;
          continue;
        }
        if ((delta === START_TOLERANCE_MS && digits > subMillisecondDigits) ||
          (delta === -START_TOLERANCE_MS && digits < subMillisecondDigits)) continue;
      }
    }
    match = item;
    matches++;
  }

  if (exact) return ok(exact);
  if (matches > 1) {
    return dateOnly
      ? err(createError(ErrorCode.NOT_FOUND, 'Multiple indexed recordings started on the requested UTC day.', {
        suggestions: ['Provide the meeting start timestamp instead of a date-only value.'],
      }))
      : err(createError(ErrorCode.NOT_FOUND, `Multiple indexed recordings started within ${TRANSCRIPT_START_TOLERANCE_MINUTES} minutes of the requested timestamp, and none matched exactly.`));
  }
  return match
    ? ok(match)
    : err(createError(ErrorCode.NOT_FOUND, `No indexed recording start matched the requested ${dateOnly ? 'UTC day' : 'timestamp'}. ${UNVERIFIED_CHAT_OCCURRENCE}`));
}

function buildTranscriptResult(
  threadId: string,
  entries: TranscriptEntry[],
  meta: Pick<TranscriptResult, 'meetingTitle' | 'recordingStartTime' | 'recordingEndTime'>
): TranscriptResult {
  return {
    ...meta,
    threadId,
    entries,
    formattedText: formatTranscriptText(entries),
    entryCount: entries.length,
    speakers: [...new Set(entries.map(e => e.speaker).filter(s => s.length > 0))],
  };
}

function parseTranscriptMediaUrl(value: string): URL | null {
  if (!URL.canParse(value)) return null;
  const url = new URL(value);
  if (url.protocol !== 'https:' || url.port || url.username || url.password) return null;
  if (url.hostname !== TRANSCRIPT_MEDIA_HOST && !url.hostname.endsWith(`.${TRANSCRIPT_MEDIA_HOST}`)) return null;
  return url;
}

/**
 * Fallback: finds the newest recording message in the meeting chat and fetches its
 * `amsTranscript` (WebVTT) from the Teams async media gateway with the skype token.
 * Returns null when the chat has no transcript link.
 */
async function getTranscriptFromMeetingChat(threadId: string): Promise<Result<TranscriptResult> | null> {
  const auth = requireMessageAuth();
  if (!auth.ok) return auth;

  // shortcut: only scans the newest MAX_THREAD_LIMIT messages, page back if busy meeting chats miss recordings
  const thread = await getThreadMessages(threadId, { limit: MAX_THREAD_LIMIT });
  if (!thread.ok) return thread;

  const recording = thread.value.messages.find(m => m.links?.some(l => l.contentType === 'amsTranscript'));
  const transcriptUrl = recording?.links?.find(l => l.contentType === 'amsTranscript')?.url;
  if (!recording || !transcriptUrl) return null;

  const mediaUrl = parseTranscriptMediaUrl(transcriptUrl);
  if (!mediaUrl) {
    return err(createError(ErrorCode.API_ERROR, 'Meeting chat transcript link does not point to the Teams media gateway.', { retryable: false }));
  }

  const response = await httpRequest<string>(mediaUrl.href, {
    method: 'GET',
    redirect: 'error',
    headers: { 'Authorization': `skype_token ${auth.value.skypeToken}` },
  });
  if (!response.ok) {
    // At this HTTP boundary AUTH_REQUIRED means the media gateway returned 403, not 401.
    if (response.error.code === ErrorCode.AUTH_REQUIRED) {
      return err(createError(ErrorCode.ACCESS_DENIED, `Meeting chat transcript download denied: ${response.error.message}`));
    }
    return response;
  }

  const entries = parseVttTranscript(String(response.value.data));
  if (entries.length === 0) {
    return err(createError(ErrorCode.NOT_FOUND, 'Transcript is empty — no speech was detected during the meeting.'));
  }

  return ok(buildTranscriptResult(threadId, entries, {
    meetingTitle: recording.content.replace(/\s*Play$/, '') || undefined,
  }));
}
