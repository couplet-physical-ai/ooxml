/**
 * `animation-bookmark-trigger`: the "On bookmark" trigger picker every
 * binding's animation panel shows.
 *
 * An effect with `trigger: 'onMediaBookmark'` waits for a media element on the
 * slide to reach one of its bookmarks (`MediaPptxElement.bookmarks`). The
 * picker is a single `<select>` whose options are every (media element,
 * bookmark) pair on the slide; each option's value packs both halves so a
 * binding only ever maps {@link listMediaBookmarkOptions} onto `<option>`s and
 * hands the chosen value back to {@link setTriggerBookmark}.
 *
 * @module render/animation-bookmark-trigger
 */
import type { PptxElement, PptxElementAnimation } from 'ooxml-core/pptx';
/** One entry of the bookmark `<select>`. */
export interface MediaBookmarkOption {
    /** Opaque `<option value>`: pass it back to {@link setTriggerBookmark}. */
    value: string;
    /** The media element the bookmark belongs to. */
    mediaId: string;
    /** The bookmark's name. */
    bookmarkName: string;
    /**
     * Display text: the bookmark name, prefixed with the media element's name
     * when the slide has more than one media element with bookmarks.
     */
    label: string;
}
/** Pack a media element id and bookmark name into an option value. */
export declare function bookmarkOptionValue(mediaId: string, bookmarkName: string): string;
/** Unpack an option value, or `undefined` for an empty / malformed one. */
export declare function parseBookmarkOptionValue(value: string): {
    mediaId: string;
    bookmarkName: string;
} | undefined;
/** Every (media element, bookmark) pair on a slide, in slide order. */
export declare function listMediaBookmarkOptions(elements: readonly PptxElement[] | undefined): MediaBookmarkOption[];
/** The option value an animation's current bookmark trigger selects ('' for none). */
export declare function selectedBookmarkOptionValue(anim: PptxElementAnimation | undefined): string;
/**
 * The fields a bookmark picker choice sets: trigger `onMediaBookmark` plus the
 * media element and bookmark. An empty value clears the bookmark but keeps the
 * trigger, so the picker can show "Select a bookmark" again. For bindings that
 * patch one animation entry instead of the whole list.
 */
export declare function bookmarkTriggerPatch(optionValue: string): Pick<PptxElementAnimation, 'trigger' | 'triggerShapeId' | 'triggerBookmark'>;
/** {@link bookmarkTriggerPatch} applied to an element's entry in the list. */
export declare function setTriggerBookmark(anims: readonly PptxElementAnimation[], elementId: string, optionValue: string): PptxElementAnimation[];
//# sourceMappingURL=animation-bookmark-trigger.d.ts.map