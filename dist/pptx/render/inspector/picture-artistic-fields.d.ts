/**
 * The inspector's artistic effect picker (PowerPoint's Picture Format >
 * Artistic Effects gallery), as a `gallery` field every binding draws with its
 * one generic renderer: one swatch per effect, each previewing the picture
 * through the effect's CSS filter (`ARTISTIC_EFFECTS`).
 *
 * @module render/inspector/picture-artistic-fields
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { InspectorSectionDescriptor } from './inspector-field-model.js';
export type PictureArtisticSection = InspectorSectionDescriptor<PptxElement, Partial<PptxElement>>;
/** The artistic effect gallery (titled: the gallery has no other heading). */
export declare const PICTURE_ARTISTIC_SECTION: PictureArtisticSection;
/** The gallery as a section list, what a generic renderer takes. */
export declare const PICTURE_ARTISTIC_SECTIONS: readonly PictureArtisticSection[];
//# sourceMappingURL=picture-artistic-fields.d.ts.map