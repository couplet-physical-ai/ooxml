/**
 * `animation-media-playback` - the DOM half of OOXML `p:cmd` media commands.
 *
 * {@link ./animation-media-commands} recognises and parses a `p:cmd` node into a
 * {@link ParsedMediaCommand}; this module applies that verb to a real
 * `<video>` / `<audio>` node during slide-show playback.
 *
 * WHY it is shared even though it touches the DOM: only the *lookup* of the
 * target node is per-binding (React keeps a shapeId -> node registry populated
 * by its media renderer; the other four query the live stage by
 * `data-element-id`). The verb mapping itself (play / pause / stop / seek, plus
 * swallowing the promise rejection from a blocked autoplay and the
 * `InvalidStateError` from seeking a not-yet-seekable element) is identical
 * everywhere, and was copied five times before this module existed. Callers
 * inject their lookup via {@link runMediaCommand}; the common `data-element-id`
 * lookup is provided here as {@link findMediaElementByElementId}.
 *
 * @module render/animation-media-playback
 */
import type { ParsedMediaCommand } from './animation-media-commands.js';
import type { TimelineStepCommand } from './animation-timeline-types.js';
/** Resolves a timeline command's `targetId` to the media node it drives. */
export type MediaElementResolver = (targetId: string) => HTMLMediaElement | null | undefined;
/**
 * Apply a parsed media verb to a media element.
 *
 * Both side effects are deliberately guarded: `play()` returns a promise that
 * rejects when autoplay policy blocks it or the element is not ready, and
 * assigning `currentTime` throws while the element has no seekable range. A
 * slide show must not surface either as an unhandled error, so both degrade to
 * a no-op.
 *
 * @returns `true` when the verb was applied.
 */
export declare function applyMediaCommandVerb(el: HTMLMediaElement, parsed: ParsedMediaCommand): boolean;
/**
 * Find the `<video>` / `<audio>` for an element id by walking `data-element-id`
 * wrappers under `root`.
 *
 * The id may sit on the media node itself or on the wrapper a binding renders
 * around it, so both shapes are accepted. Pass the slide stage as `root` where
 * possible: the thumbnail rail and the off-screen export stage carry the same
 * element ids, and a document-wide lookup can therefore hit the wrong copy.
 *
 * Returns `undefined` outside a DOM (SSR / node tests) rather than throwing.
 */
export declare function findMediaElementByElementId(targetId: string, root?: ParentNode | null): HTMLMediaElement | undefined;
/**
 * Run a timeline media command against whatever node `resolve` hands back.
 *
 * @returns `false` when the target cannot be resolved or the command string has
 * no browser mapping, so the caller can treat the step as a no-op.
 */
export declare function runMediaCommand(command: TimelineStepCommand, resolve: MediaElementResolver): boolean;
/**
 * Run a timeline media command against the live DOM, resolving the target by
 * `data-element-id`. The default for bindings without an element registry.
 *
 * @param frameRoot - Lazily resolves the slide stage to scope the lookup to;
 * omit to search the whole document.
 */
export declare function executeMediaCommandInDom(command: TimelineStepCommand, frameRoot?: () => HTMLElement | null): boolean;
/**
 * `ppaction://media`: toggle play/pause on the `<video>` / `<audio>` embedded
 * in `elementId`'s rendered subtree, scoped to `root` (the presentation stage).
 *
 * A click carrying this action targets the CLICKED element's own media, as
 * opposed to a `media` element's normal inline transport controls. A missing
 * element, or one carrying no playable media, is a silent no-op.
 *
 * Every binding's action runner calls this; it deliberately resolves the node
 * through {@link findMediaElementByElementId} (an attribute compare) rather
 * than splicing the id into a selector string, so an id never needs escaping.
 *
 * @returns `true` when a media element was found and toggled.
 */
export declare function toggleStageElementMedia(root: ParentNode | null | undefined, elementId: string | undefined): boolean;
//# sourceMappingURL=animation-media-playback.d.ts.map