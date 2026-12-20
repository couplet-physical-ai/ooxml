/**
 * `motion-path-authoring`: apply, edit, remove and preview a motion path on the
 * editor's slide-level `animations[]` model.
 *
 * WHY a bucket of its own: `PptxElementAnimation` models entrance / emphasis /
 * exit as named presets, but a motion path is geometry, not a preset name. It
 * therefore lives in the sibling `motionPath` field (which core already
 * serialises to a real `p:animMotion` node AND preserves in the editor
 * extension), and the same entry's `trigger` / `durationMs` / `delayMs` /
 * `order` drive it exactly as they drive the other three buckets. That is why
 * these helpers upsert the SAME entry rather than adding a second one: one
 * element, one timeline row, whichever effects it carries.
 *
 * Pure: no DOM, no framework. Bindings own the gallery, the canvas overlay and
 * the `<style>` injection.
 *
 * @module render/motion-path-authoring
 */
import type { PptxElementAnimation, PptxAnimationTimingCurve, PptxNativeAnimation, PptxSlide } from 'ooxml-core/pptx';
import type { AnimationPreviewDescriptor } from './animation-preview.js';
/**
 * The bucket a ribbon gallery click targets. Widens the three preset buckets
 * with `motionPath` so a binding's single "apply animation" callback can carry
 * a motion-path preset id too, instead of every binding growing a second
 * callback threaded through the same six components.
 */
export type AnimationApplyGroup = 'entrance' | 'emphasis' | 'exit' | 'motionPath';
/** Duration PowerPoint gives a freshly applied motion path. */
export declare const DEFAULT_MOTION_PATH_DURATION_MS = 2000;
/** Read the motion path applied to an element, if any. */
export declare function motionPathFor(animations: readonly PptxElementAnimation[], elementId: string): string | undefined;
/** Whether the element currently carries a motion path. */
export declare function hasMotionPath(animations: readonly PptxElementAnimation[], elementId: string): boolean;
/**
 * Set (or replace) the raw motion path on an element, creating the animation
 * entry when the element had none. `pathEditMode` is pinned to `relative`
 * because the catalogue's coordinates are offsets from the element centre,
 * which is what a `relative` path means on the wire.
 */
export declare function setMotionPath(animations: readonly PptxElementAnimation[], elementId: string, path: string): PptxElementAnimation[];
/**
 * Apply a catalogue preset by id. Unknown ids leave the list untouched so a
 * stale UI id can never blank an existing path.
 */
export declare function applyMotionPathPreset(animations: readonly PptxElementAnimation[], elementId: string, presetId: string): PptxElementAnimation[];
/**
 * Clear the motion path. The whole entry is dropped when nothing else is left
 * on it, so removing the only effect does not leave an empty timeline row
 * behind (the same rule the preset setters follow).
 */
export declare function clearMotionPath(animations: readonly PptxElementAnimation[], elementId: string): PptxElementAnimation[];
/**
 * Project the editor's motion paths onto the native-timeline model so a path
 * applied in this session plays in the slide show BEFORE the deck is saved.
 *
 * WHY it is needed: the slide-show engine reads `slide.nativeAnimations`, which
 * is only regenerated from `slide.animations` when the file is written. Without
 * this bridge a user would apply a path, press play, see nothing, and only get
 * the motion after a save + reload round trip.
 *
 * Any element already carrying a native motion path is skipped, so a reloaded
 * deck (where the same path exists in BOTH models) never plays it twice.
 */
export declare function motionPathNativeAnimations(slide: PptxSlide): PptxNativeAnimation[];
/**
 * Build the preview descriptor that plays a motion path on the canvas: the
 * `@keyframes` block plus the `animation` shorthand a binding assigns to the
 * element. Mirrors {@link buildPreviewAnimation} for the preset buckets so a
 * binding's existing preview player only needs one extra branch.
 */
export declare function buildMotionPathPreview(args: {
    path: string;
    slideWidth: number;
    slideHeight: number;
    durationMs?: number;
    delayMs?: number;
    timingCurve?: PptxAnimationTimingCurve;
    /** Disambiguates concurrent previews; defaults to a stable name. */
    uid?: string | number;
}): AnimationPreviewDescriptor | undefined;
//# sourceMappingURL=motion-path-authoring.d.ts.map