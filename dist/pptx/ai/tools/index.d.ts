/**
 * Barrel for the AI tool layer: the execution context, the MCP-backed and
 * viewer-only tool registries, the live-deck tool runner, and the assembler
 * that turns them into an AI SDK `ToolSet`.
 */
export type { AiToolContext, AiToolExecutor, DeckWrite, WriteRouteResult } from './executor-base.js';
export { routeDeckWrite, routeWrite, requireSlide, requireElement } from './executor-base.js';
export { allToolNames, buildToolExecutors, buildToolSet, enabledToolNames } from './registry.js';
export type { BoundExecutor } from './registry.js';
export { MCP_TOOL_ENTRIES } from './mcp-registry.js';
export type { McpToolEntry, McpToolName } from './mcp-registry.js';
export { BESPOKE_TOOL_ENTRIES } from './bespoke-registry.js';
export type { BespokeToolEntry, BespokeToolName } from './bespoke-registry.js';
export { runSharedTool } from './shared-tool-runner.js';
export type { SharedToolCommit, SharedToolFn, SharedToolSpec } from './shared-tool-runner.js';
//# sourceMappingURL=index.d.ts.map