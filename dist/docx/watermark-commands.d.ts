import type { DocumentModel, PictureWatermarkSpec, WatermarkSpec } from 'ooxml-core/docx';
/** A text or picture watermark, as the Printed Watermark dialog sets it. */
export type AnyWatermark = WatermarkSpec | PictureWatermarkSpec;
export declare const isPictureWatermark: (spec: AnyWatermark | undefined) => spec is PictureWatermarkSpec;
/** The first watermark in any header, or undefined. */
export declare function currentWatermark(model: DocumentModel): AnyWatermark | undefined;
/**
 * Layout > Watermark: sets (or, with undefined, removes) the text watermark in the document's
 * headers. The first section gets a default header if it has none; every other header story the
 * document already has is updated too, and a part shared by several sections changes once for all.
 */
export declare function withWatermark(model: DocumentModel, spec: AnyWatermark | undefined, newId: () => string): DocumentModel;
