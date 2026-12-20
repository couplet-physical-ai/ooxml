import type { PptxSlide } from 'ooxml-core/pptx';
export interface PresentationLoopInput {
    loopContinuously?: boolean;
    showType?: string;
}
export declare function shouldLoopContinuously(input: PresentationLoopInput): boolean;
/**
 * PowerPoint's "On Mouse Click" advance gate. An on-slide click / tap / swipe
 * advances the show only when the current slide's transition allows it: a slide
 * whose transition sets `advanceOnClick` to false is advanced solely by timings
 * or by explicit navigation (keyboard, on-screen next/prev buttons). An
 * undefined flag defaults to allowed, preserving the historical
 * click-to-advance behaviour.
 *
 * Only the click / tap / swipe advance may consult this. Keyboard, on-screen
 * next/prev buttons and timed auto-advance must never be gated by it.
 */
export declare function isClickAdvanceAllowed(slide: PptxSlide | undefined): boolean;
/**
 * PowerPoint's "After: <n>" timed advance (`p:transition/@advTm`, milliseconds).
 *
 * Returns the delay a slide show must wait before stepping to the next slide on
 * its own, or `undefined` when the slide waits for input instead. Timings are
 * honoured unless the show is explicitly set to manual advance
 * (`PptxPresentationProperties.advanceMode === 'manual'`, surfaced here as
 * `useTimings: false`); an unset flag keeps them, matching PowerPoint's default
 * "Using timings, if present".
 *
 * This pairs with {@link isClickAdvanceAllowed}: a slide authored with
 * `advClick="0" advTm="…"` is advanced ONLY by this timer, so a binding that
 * honours the click gate without also running the timer leaves the show
 * permanently stuck on that slide with no visible response to input.
 */
export declare function resolveAutoAdvanceDelayMs(slide: PptxSlide | undefined, options?: {
    useTimings?: boolean;
}): number | undefined;
/**
 * Click targets that own their own click during a running show and must never
 * also step the slide on: hyperlinks and action buttons (PowerPoint follows the
 * link instead of advancing), media transport, form controls, and anything
 * inside a dialog. `[data-pptx-action]` is the attribute every binding stamps
 * on an element carrying an on-click action. `[data-pptx-anim-trigger]` (see
 * `PRESENTATION_ANIM_TRIGGER_ATTRIBUTE`) is the animation playback pass's
 * marker for a shape whose click plays its own animation sequence  -  the show
 * must not advance under it either.
 */
export declare const PRESENTATION_INERT_CLICK_SELECTOR = "a, button, input, select, textarea, video, audio, [data-pptx-action], [data-pptx-anim-trigger], [role=\"dialog\"]";
/**
 * Whether a click on `target` is PowerPoint's "On Mouse Click" advance rather
 * than an interaction with live slide content or show chrome.
 *
 * Only decides whether the click *reaches* the advance; whether the advance is
 * then allowed is {@link isClickAdvanceAllowed}'s job.
 */
export declare function isPresentationAdvanceClick(target: unknown): boolean;
export declare function applyRehearsalTimings(slides: readonly PptxSlide[], timings: Readonly<Record<number, number>>): PptxSlide[];
export interface EntranceAnimationEntry {
    entrance?: boolean;
    order?: number;
    elementId: string;
    delayMs?: number;
    [key: string]: unknown;
}
export declare function sortEntranceAnimations<T extends EntranceAnimationEntry>(animations: readonly T[]): T[];
export declare function computeEntranceAnimationDelay(delayMs: number | undefined, animationIndex: number): number;
//# sourceMappingURL=presentation-setup.d.ts.map