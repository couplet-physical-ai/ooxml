/**
 * The single source of truth for the assistant's document tools: the exact
 * `pptx-viewer-mcp` tool functions and zod schemas, run against the LIVE deck
 * via {@link runSharedTool}. This is what "the AI uses the MCP under the hood"
 * means in a browser: one tool implementation, two front-ends (the stdio MCP
 * server and this in-viewer panel).
 *
 * Each entry pairs the MCP zod schema (with the server-only `filePath` field
 * omitted, since the AI operates on the open deck, not a path) with the MCP
 * function and a commit strategy ({@link SharedToolSpec.commit}). Read tools
 * return data; every write goes through the active write policy and lands
 * through the bridge write its commit strategy names.
 *
 * Viewer-only concepts with no MCP equivalent (navigation, whole-deck outline,
 * table merge) live in the bespoke executors and are merged in by the registry.
 */
import type { z } from 'zod';
import type { SharedToolSpec } from './shared-tool-runner.js';
/** A document tool sourced from `pptx-viewer-mcp`. */
export interface McpToolEntry {
    /** Model-facing description. */
    description: string;
    /** Input schema with the server-only `filePath` field removed. */
    schema: z.ZodTypeAny;
    /** How to run and commit it against the live deck. */
    spec: SharedToolSpec;
}
/**
 * Every MCP-backed tool the assistant can call on the live deck, keyed by the
 * MCP tool name. Presentation-level (`deck`) tools require the binding to
 * implement {@link PptxAiBridge.applyDeckData}; otherwise they report they are
 * unavailable in this viewer.
 */
export declare const MCP_TOOL_ENTRIES: Record<string, McpToolEntry>;
/** All MCP-backed tool names. */
export type McpToolName = keyof typeof MCP_TOOL_ENTRIES;
//# sourceMappingURL=mcp-registry.d.ts.map