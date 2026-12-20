/**
 * `transition-preview` - Transitions > Preview, as one behaviour every binding
 * calls instead of five different non-behaviours.
 *
 * WHY shared, and why it does not simply re-commit the transition: the button
 * was a no-op in vanilla, started the whole slide show in angular, and in
 * react/vue/svelte re-committed the slide's OWN transition, which writes the
 * values the slide already had. That last one is a no-op the user can see
 * nothing of, and no assertion can tell it apart from the vanilla version. What
 * PowerPoint's Preview does is REPLAY the transition on the slide being edited,
 * without touching the deck, so that is what this does.
 *
 * The replay is built out of the same `slide-transition-css` animation the
 * presentation overlay plays, so a preview cannot drift from the real thing.
 * Two layers are added INSIDE the stage element (never around it: the stage
 * carries the editor's `transform: scale(...)`, and a CSS animation that
 * animates `transform` on that element would drop the zoom for the length of
 * the preview, which is what a first attempt at this did):
 *
 *  1. a cover painted with the stage's own background, hiding the slide, and
 *  2. a static clone of the slide's content, animated with the transition's
 *     INCOMING animation, so the content arrives exactly as it would in a show.
 *
 * Both layers are inert (`aria-hidden`, `pointer-events: none`, and stripped of
 * the `data-element-id` markers the specs count) and are removed when the
 * animation ends. While a preview is running the stage carries
 * `data-pptx-transition-preview="<type>"`, which is the framework-neutral hook
 * the e2e suite asserts on: a Preview button wired to nothing never sets it.
 *
 * @module render/transition-preview
 */
import type { PptxSlideTransition } from 'ooxml-core/pptx';
/** Marks the stage element for as long as a preview is playing. */
export declare const TRANSITION_PREVIEW_ATTR = "data-pptx-transition-preview";
/**
 * The slide the user is editing.
 *
 * `aria-roledescription="slide"` is the region marker all five bindings emit
 * and every framework-neutral spec already selects on; thumbnails reuse it in
 * some bindings, and all five render the main canvas ahead of the rail, so the
 * FIRST match is the editing surface.
 */
export declare function findSlideStage(doc: Document): HTMLElement | null;
/**
 * Replay `transition` on the slide stage. Returns false when there is nothing
 * to play (no stage, no transition, or an instant one), so a caller can leave
 * the control inert rather than pretending.
 */
export declare function playSlideTransitionPreview(transition: PptxSlideTransition | undefined, doc: Document): boolean;
//# sourceMappingURL=transition-preview.d.ts.map