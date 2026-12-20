/**
 * The inspector's media playback options (PowerPoint's Playback tab: volume,
 * start, play across slides, loop, full screen, hide while not playing, fades
 * and speed), as field descriptors every binding draws with its one generic
 * renderer.
 *
 * The descriptors read a `PptxElement` and write a `Partial<PptxElement>` of
 * the media fields they touch; a non-media element reads defaults and writes
 * nothing. A switched-off flag and a zero fade clear their field instead of
 * writing `false` or `0`, so an untouched clip saves as it loaded. Play across
 * slides starts the clip automatically, as PowerPoint's option does. The
 * transport, the trim timeline (`media-trim-range.ts`) and the bookmarks stay
 * native templates beside them.
 *
 * @module render/inspector/media-playback-fields
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { InspectorSectionDescriptor } from './inspector-field-model.js';
export type MediaPlaybackSection = InspectorSectionDescriptor<PptxElement, Partial<PptxElement>>;
/** The playback options (untitled: the media pane heads them). */
export declare const MEDIA_PLAYBACK_SECTION: MediaPlaybackSection;
/** The playback options as a section list, what a generic renderer takes. */
export declare const MEDIA_PLAYBACK_SECTIONS: readonly MediaPlaybackSection[];
//# sourceMappingURL=media-playback-fields.d.ts.map