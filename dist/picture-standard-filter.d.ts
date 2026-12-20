import { type DrawingStandardPictureEffect } from 'ooxml-core/drawingml';
export declare function standardPictureFilter(doc: Document, effect: DrawingStandardPictureEffect, scheme?: Readonly<Record<string, string>>, prefix?: string): {
    nodes: SVGElement[];
    unapplied?: string;
};
