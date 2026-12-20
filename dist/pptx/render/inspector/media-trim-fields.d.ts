/**
 * The inspector's media trim fields (PowerPoint's Trim Audio / Trim Video
 * start and end times), as field descriptors every binding draws with its one
 * generic renderer, bounded at render time by the clip's live duration
 * (`maxOf`).
 *
 * The target is the clip with the duration its preview reports
 * ({@link MediaTrimTarget}); times are shown in seconds. The end is shown as
 * the absolute stop time a user thinks in, while the element keeps
 * `p14:trim/@end`'s distance from the clip's tail (`media-trim-range.ts`); the
 * end field appears once the duration is known, since there is no tail to
 * measure from before. The start cannot pass the end, nor the end the clip.
 * The scrub-bar timeline and Reset Trim stay native.
 *
 * @module render/inspector/media-trim-fields
 */
import type { MediaPptxElement, PptxElement } from 'ooxml-core/pptx';
import type { InspectorSectionDescriptor } from './inspector-field-model.js';
/** A clip and the duration its preview reports (0 while unknown). */
export interface MediaTrimTarget {
    media: MediaPptxElement;
    durationMs: number;
}
export type MediaTrimSection = InspectorSectionDescriptor<MediaTrimTarget, Partial<PptxElement>>;
/** The start and end times (untitled: the media pane heads them). */
export declare const MEDIA_TRIM_SECTION: MediaTrimSection;
/** The trim fields as a section list, what a generic renderer takes. */
export declare const MEDIA_TRIM_SECTIONS: readonly MediaTrimSection[];
//# sourceMappingURL=media-trim-fields.d.ts.map