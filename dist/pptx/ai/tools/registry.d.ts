/**
 * Tool registry: unifies the MCP-backed document tools ({@link MCP_TOOL_ENTRIES},
 * the exact `pptx-viewer-mcp` functions + schemas run against the live deck) and
 * the viewer-only bespoke tools ({@link BESPOKE_TOOL_ENTRIES}: navigation, deck
 * outline, element/notes readers, table merge) into one name-keyed table, then
 * turns the active subset into an AI SDK `ToolSet`.
 *
 * Two `ToolSet` flavours are produced from the same executors:
 * - schema-only (no `execute`): for `'endpoint'` connections, where the server
 *   owns the model loop and the client runs tools via `onToolCall`.
 * - with `execute`: for `'model'` connections, where an in-process agent runs
 *   the tool loop locally.
 */
import type { ToolSet } from 'ai';
import type { PptxAiBridge } from '../bridge.js';
import type { PptxAiConfig, PptxAiToolName } from '../config.js';
import type { AiSdkModule } from '../loader.js';
import type { ProposalStore } from '../proposals.js';
import type { RunLimiter } from '../run-limits.js';
/** An executor pre-bound to its execution context. */
export type BoundExecutor = (input: unknown) => Promise<unknown>;
/** Every tool name the assistant knows about (MCP-backed + bespoke). */
export declare function allToolNames(): PptxAiToolName[];
/** Resolve which tool names are active given the config allow/deny lists. */
export declare function enabledToolNames(config: PptxAiConfig): PptxAiToolName[];
/**
 * Build the map of active tool executors, each bound to `{ bridge, proposals,
 * writePolicy }`. Every call is counted against the run limits and validated
 * here, before any tool code runs. Used by `onToolCall` (endpoint mode) and by
 * the with-execute tool set (model mode).
 */
export declare function buildToolExecutors(bridge: PptxAiBridge, proposals: ProposalStore, config: PptxAiConfig, limiter?: RunLimiter): Map<PptxAiToolName, BoundExecutor>;
/**
 * Build an AI SDK `ToolSet` for the active tools. When `withExecute` is true,
 * each tool's `execute` dispatches to the bound executor (model mode); when
 * false, the tools are schema-only (endpoint mode). Host `extra` tools are
 * merged last and win on name collisions.
 */
export declare function buildToolSet(sdk: AiSdkModule, config: PptxAiConfig, executors: Map<PptxAiToolName, BoundExecutor>, options: {
    withExecute: boolean;
}): ToolSet;
//# sourceMappingURL=registry.d.ts.map