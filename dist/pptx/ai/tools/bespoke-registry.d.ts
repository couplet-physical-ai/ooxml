/**
 * Viewer-only tools that have no `pptx-viewer-mcp` equivalent, so they stay
 * bespoke: navigation (view-state, not document edits), the whole-deck outline
 * and single-element/notes readers (tuned to return model-friendly markdown and
 * inventories from the LIVE edited deck), and the deterministic table merge used
 * by the "merge the selected tables" chat directive. Everything that edits the
 * document, or has a richer MCP counterpart, goes through {@link MCP_TOOL_ENTRIES}.
 */
import { z } from 'zod';
import type { AiToolExecutor } from './executor-base.js';
/** A viewer-only tool: local schema + a bridge-bound executor. */
export interface BespokeToolEntry {
    description: string;
    schema: z.ZodTypeAny;
    executor: AiToolExecutor;
}
/** Viewer-only tools keyed by name. */
export declare const BESPOKE_TOOL_ENTRIES: Record<string, BespokeToolEntry>;
/** All viewer-only tool names. */
export type BespokeToolName = keyof typeof BESPOKE_TOOL_ENTRIES;
//# sourceMappingURL=bespoke-registry.d.ts.map