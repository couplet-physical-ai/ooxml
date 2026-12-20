/**
 * What an open plain (not list) inline editor shows, against the model it edits.
 *
 * Such an editor draws the runs itself, so nothing redraws it when the model changes under it, and
 * a format during the edit puts the typed text in the model before the edit ends. This module keeps
 * the two apart: {@link syncLiveText} shows a change somebody else made (undo, a collaborator,
 * Replace), {@link liveTextNeedsCommit} compares what is typed with the model as it is now, and
 * {@link deferWhileComposing} holds a format back until an IME has finished its characters.
 *
 * @module render/live-text-session
 */
import type { PptxElement } from 'ooxml-core/pptx';
/** Start following `surface`, just seeded with the text of `element`. Once per editor. */
export declare function trackLiveText(surface: HTMLElement, element: PptxElement): void;
/** Record that `surface` now shows `element`, which the caller is about to write to the model. */
export declare function noteLiveTextDrawn(surface: HTMLElement, element: PptxElement): void;
/**
 * Hold `run`, a format for the element `target` names, back while the open editor has an IME
 * composition: redrawing the runs under it would cut the word short. True when it was held. It runs
 * once the composition has ended, and is dropped when that editor has closed or `target` names
 * another element by then: callers read the selection again, and their patch may carry the runs of
 * the text it was made for.
 */
export declare function deferWhileComposing(target: () => string | null | undefined, run: () => void): boolean;
/** Draw the runs of `element` in `surface` again; the caller restores the selection. */
export declare function drawLiveText(surface: HTMLElement, element: PptxElement, text: string): void;
/**
 * Show a model change the open editor did not make itself. New formatting goes onto the text being
 * typed; a new text (an undone edit, a replacement) replaces it, as in the list editors. Call it
 * with the current element whenever the model changes; anything the editor already shows is ignored.
 */
export declare function syncLiveText(surface: HTMLElement | null | undefined, element: PptxElement): void;
/**
 * Whether ending the edit with `text` has to write it: it differs from the model as it is now, which
 * may already hold text typed before a format. An untouched editor writes nothing.
 */
export declare function liveTextNeedsCommit(surface: HTMLElement | null | undefined, element: PptxElement, text: string): boolean;
//# sourceMappingURL=live-text-session.d.ts.map