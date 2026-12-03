/**
 * Tool registry - centralised tool management.
 * 
 * All tools are registered here and can be looked up by name.
 */

import type { Tool } from '@modelcontextprotocol/sdk/types.js';
import type { z } from 'zod';
import type { ToolResult } from './index.js';
import { ErrorCode, createError } from '../types/errors.js';

/** Type-erased tool entry for the registry — avoids generic variance issues. */
interface RegistryEntry {
  definition: Tool;
  schema: z.ZodTypeAny;
  handler: (input: z.output<z.ZodTypeAny>, signal?: AbortSignal) => Promise<ToolResult>;
}

import { sectionTools } from './section-tools.js';
import { searchTools } from './search-tools.js';
import { messageTools } from './message-tools.js';
import { peopleTools } from './people-tools.js';
import { authTools } from './auth-tools.js';
import { meetingTools } from './meeting-tools.js';
import { fileTools } from './file-tools.js';
import { tagTools } from './tag-tools.js';
import { assignmentTools } from './assignment-tools.js';

// ─────────────────────────────────────────────────────────────────────────────
// Registry
// ─────────────────────────────────────────────────────────────────────────────

/** All registered tools (cast to base type for registry). */
const allTools: RegistryEntry[] = [
  ...searchTools,
  ...messageTools,
  ...sectionTools,
  ...peopleTools,
  ...authTools,
  ...meetingTools,
  ...fileTools,
  ...tagTools,
  ...assignmentTools,
];

/**
 * Tool names grouped by category, for `msteams help`. Derived from the same
 * arrays as the registry, so a new tool appears in help automatically.
 */
export const toolCategories: Array<{ name: string; tools: string[] }> = [
  { name: 'Account', tools: [...authTools, ...peopleTools].map(t => t.definition.name) },
  { name: 'Search', tools: searchTools.map(t => t.definition.name) },
  { name: 'Messages', tools: [...messageTools, ...sectionTools].map(t => t.definition.name) },
  { name: 'Meetings', tools: meetingTools.map(t => t.definition.name) },
  { name: 'Files', tools: [...fileTools, ...tagTools].map(t => t.definition.name) },
  { name: 'Assignments', tools: assignmentTools.map(t => t.definition.name) },
];

/** Lookup map for tools by name. */
const toolsByName = new Map<string, RegistryEntry>(
  allTools.map(tool => [tool.definition.name, tool])
);

/** New tools stay unavailable in read-only mode until their effects are reviewed. */
const readOnlyToolPolicy: Record<string, true | string | undefined> = {
  m365_login: 'forceNew',
  m365_status: true,
  teams_search: true,
  teams_get_thread: 'markRead',
  teams_find_channel: true,
  outlook_search_email: true,
  teams_get_email: true,
  teams_get_favorites: true,
  teams_get_sections: true,
  teams_get_chat: true,
  teams_get_unread: true,
  teams_get_activity: true,
  teams_search_emoji: true,
  teams_get_saved_messages: true,
  teams_get_followed_threads: true,
  teams_get_message: true,
  teams_list_chats: true,
  teams_wait_for_reply: true,
  teams_get_new_messages: true,
  teams_get_me: true,
  teams_search_people: true,
  teams_get_frequent_contacts: true,
  teams_get_person: true,
  teams_get_meetings: true,
  teams_get_transcript: true,
  teams_get_shared_files: true,
  teams_get_tags: true,
  teams_list_assignments: true,
  teams_get_assignment: true,
};

/** Whether a successful call only returns data and can be discarded after a session change. */
export function isReadOnlyToolCall(name: string, args: Record<string, unknown>): boolean {
  if (!Object.hasOwn(readOnlyToolPolicy, name)) return false;
  const flag = readOnlyToolPolicy[name];
  return flag === true || (typeof flag === 'string' && args[flag] !== true);
}

function isReadOnlyMode(): boolean {
  return process.env.TEAMS_MCP_READ_ONLY === 'true';
}

function readOnlyError(message: string): Extract<ToolResult, { success: false }> {
  return {
    success: false,
    error: createError(ErrorCode.ACCESS_DENIED, message, { suggestions: [] }),
  };
}

// ─────────────────────────────────────────────────────────────────────────────
// Public API
// ─────────────────────────────────────────────────────────────────────────────

/**
 * Gets the available tool definitions for MCP ListTools.
 */
export function getToolDefinitions(): Tool[] {
  if (!isReadOnlyMode()) return allTools.map(tool => tool.definition);

  const definitions: Tool[] = [];
  for (const { definition } of allTools) {
    if (!Object.hasOwn(readOnlyToolPolicy, definition.name)) continue;

    const flag = readOnlyToolPolicy[definition.name];
    definitions.push(typeof flag !== 'string' ? definition : {
      ...definition,
      description: `${definition.description} In read-only mode, ${flag} must be false.`,
      inputSchema: {
        ...definition.inputSchema,
        properties: {
          ...definition.inputSchema.properties,
          [flag]: { type: 'boolean', const: false, description: 'Disabled in read-only mode. Omit or set to false.' },
        },
      },
    });
  }
  return definitions;
}

/**
 * Gets a tool by name.
 */
export function getTool(name: string): RegistryEntry | undefined {
  if (isReadOnlyMode() && !Object.hasOwn(readOnlyToolPolicy, name)) return undefined;
  return toolsByName.get(name);
}

/** Validate and enforce the tool policy before doing any session or browser work. */
export function prepareToolCall(
  name: string,
  args: unknown,
): Extract<ToolResult, { success: false }> | { success: true; invoke: (signal?: AbortSignal) => Promise<ToolResult> } {
  const tool = getTool(name);
  
  if (!tool) {
    if (toolsByName.has(name)) {
      return readOnlyError(`${name} is disabled in read-only mode.`);
    }
    return {
      success: false,
      error: createError(ErrorCode.INVALID_INPUT, `Unknown tool: ${name}`, { retryable: false }),
    };
  }

  // Validate input
  const parseResult = tool.schema.safeParse(args);
  if (!parseResult.success) {
    return {
      success: false,
      error: createError(ErrorCode.INVALID_INPUT, `Invalid input: ${parseResult.error.message}`, { retryable: false }),
    };
  }

  const flag = isReadOnlyMode() ? readOnlyToolPolicy[name] : undefined;
  if (typeof flag === 'string' && parseResult.data[flag] === true) {
    return readOnlyError(`${name} cannot be called with ${flag}: true in read-only mode.`);
  }

  return { success: true, invoke: signal => tool.handler(parseResult.data, signal) };
}

export async function invokeTool(name: string, args: unknown, signal?: AbortSignal): Promise<ToolResult> {
  const call = prepareToolCall(name, args);
  return call.success ? call.invoke(signal) : call;
}

/**
 * Checks if a tool exists.
 */
export function hasTool(name: string): boolean {
  return getTool(name) !== undefined;
}
