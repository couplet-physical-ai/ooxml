import { type DrawingPictureEffect } from 'ooxml-core/drawingml';
/** Ordered supported picture effects. Unknown operations remain in the model and are reported. */
export declare function pictureEffectFilter(doc: Document, defs: SVGDefsElement, effects: readonly DrawingPictureEffect[], scheme?: Readonly<Record<string, string>>): {
    filter?: string;
    unapplied: string[];
    approximated?: string[];
};
