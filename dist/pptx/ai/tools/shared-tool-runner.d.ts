/**
 * The seam that lets the in-viewer AI assistant run the SAME tool logic the
 * `pptx-viewer-mcp` server exposes, against the LIVE open deck instead of a file
 * on disk.
 *
 * Each MCP tool is a pure(ish) `PptxData` transform: `fn(ctx, params) ->
 * { pptxData, result, dirty }`. Here we assemble a working {@link PptxData} from
 * the bridge's live slides + theme (overlaid on the binding's full parsed data
 * when it exposes {@link PptxAiBridge.getDeckData}), run the transform, and send
 * every write through {@link routeDeckWrite}, so the active write policy decides
 * whether it is applied or held for review. The commit strategy only names the
 * bridge write that lands it as one Ctrl+Z:
 *
 * - `slides` -> {@link PptxAiBridge.applySlidesUpdate}.
 * - `theme`  -> {@link PptxAiBridge.applyTheme}.
 * - `deck`   -> {@link PptxAiBridge.applyDeckData} for presentation-level state
 *   (metadata, sections, canvas size, presentation properties); reported as
 *   unavailable when the binding does not implement that optional seam.
 * - `read`   -> return the tool's result value, no commit.
 */
import type { ToolContext, ToolResult } from 'ooxml-core/pptx/automation';
import type { AiToolContext } from './executor-base.js';
/** How a shared tool's output is committed to the live deck. */
export type SharedToolCommit = 'read' | 'slides' | 'theme' | 'deck';
/** An MCP tool function: a `PptxData` transform. Params exclude `filePath`. */
export type SharedToolFn = (ctx: ToolContext, params: never) => ToolResult<unknown> | Promise<ToolResult<unknown>>;
/** Registry metadata needed to run and commit one shared tool. */
export interface SharedToolSpec {
    /** The `pptx-viewer-mcp` tool function. */
    fn: SharedToolFn;
    /** Commit strategy for the tool's `PptxData` output. */
    commit: SharedToolCommit;
    /** History-entry / proposal label used when the tool writes. */
    label: string;
    /** Force explicit approval before applying (e.g. slide deletion). */
    forceApproval?: boolean;
}
/**
 * Run one `pptx-viewer-mcp` tool on a private copy of the live deck and route
 * any change through the write policy. Returns a JSON-serialisable value for
 * the model: the tool's own result for reads, plus write-routing status
 * (`staged` / `applied` / `proposalId` / `summary`) for writes.
 */
export declare function runSharedTool(ctx: AiToolContext, spec: SharedToolSpec, input: unknown): Promise<unknown>;
//# sourceMappingURL=shared-tool-runner.d.ts.map