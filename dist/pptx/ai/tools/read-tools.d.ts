/**
 * Read-only tool executors: deck overview, per-slide markdown + element
 * inventory, single-element inspection, speaker notes, text search, and theme.
 * None of these mutate the deck, so they bypass the write-policy router.
 */
import type { AiToolExecutor } from './executor-base.js';
/** Read-only executors keyed by tool name. */
export declare const readExecutors: {
    get_deck_overview: AiToolExecutor;
    get_slide: AiToolExecutor;
    get_element: AiToolExecutor;
    get_speaker_notes: AiToolExecutor;
    find_text: AiToolExecutor;
    get_theme: AiToolExecutor;
};
//# sourceMappingURL=read-tools.d.ts.map