/**
 * Focused-target context: when the user scopes the assistant to specific slides
 * or elements (via {@link PptxAiBridge.getFocusedTargets}), this module turns
 * those targets into a compact text block the model is told to focus on, and
 * assembles the full per-turn deck context (the normal {@link PptxAiContextStrategy}
 * output plus the focus block).
 */
import type { PptxAiBridge } from './bridge.js';
import type { PptxAiContextStrategy } from './config.js';
/** Tuning knobs for the focus block (all optional, with conservative defaults). */
export interface FocusedContextOptions {
    /** Token cap for the entire focus block. Default `1500`. */
    maxTokens?: number;
    /** Max table cells rendered per element target before truncation. Default `60`. */
    maxTableCells?: number;
}
/**
 * Build the focus block for the bridge's current focused targets, or `undefined`
 * when the bridge exposes no targets (method absent or empty). The block is
 * prefixed so the model treats these targets as the scope of the request.
 */
export declare function buildFocusedTargetsContext(bridge: PptxAiBridge, options?: FocusedContextOptions): string | undefined;
/**
 * Assemble the full per-turn deck context: the configured
 * {@link PptxAiContextStrategy} output (whole-deck outline / current slide /
 * none) followed by the focused-targets block when the user has scoped the
 * assistant. Returns an empty string when there is nothing to add.
 */
export declare function buildDeckContext(bridge: PptxAiBridge, options: {
    strategy: PptxAiContextStrategy;
    maxTokens?: number;
    focus?: FocusedContextOptions;
}): Promise<string>;
//# sourceMappingURL=focused-context.d.ts.map