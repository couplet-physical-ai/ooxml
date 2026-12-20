/**
 * Pure derivation of the on-canvas focus target a running tool refers to, so
 * the viewer can behave like a live collaborator: as the assistant reads or
 * edits the deck, the canvas navigates to the relevant slide and highlights the
 * element(s) the tool is touching.
 *
 * The mapping is intentionally structural (it reads well-known input fields:
 * `slideIndex`, `elementId`, `elementIdA/B`, `elementIds`, `slideIndexes`,
 * `newOrder`) and framework-agnostic, so every binding drives the same live
 * focus. It NEVER performs navigation itself; it only says "what to look at".
 */
/** The slide / element(s) a tool invocation is focused on. */
export interface ToolCanvasTarget {
    /** Zero-based slide index to navigate to, when the tool names one. */
    slideIndex?: number;
    /** Element ids on that slide to highlight (may be empty for slide-level tools). */
    elementIds: string[];
}
/**
 * Derive the canvas focus target for a tool call from its name + input.
 * Returns `null` when the tool has no single slide/element to point at (e.g.
 * `get_deck_overview`, `get_theme`, `find_text`, `replace_all`, theme edits),
 * so the caller can skip navigation and leave the canvas where it is.
 */
export declare function toolCanvasTarget(toolName: string, input: unknown): ToolCanvasTarget | null;
//# sourceMappingURL=tool-target.d.ts.map