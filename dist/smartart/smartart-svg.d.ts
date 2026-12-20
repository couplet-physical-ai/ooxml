import type { DiagramPictureResolver } from './smartart-picture.js';
import type { DiagramDrawing } from 'ooxml-core/diagram';
import type { DrawingColor } from 'ooxml-core/drawingml';
export interface SmartArtRenderReport {
    shapeCount: number;
    /** Preset geometries drawn as a plain rectangle because no outline is available here. */
    approximatedGeometries: string[];
    /** Shapes that carry 3D the painter cannot draw: drawn flat, the 3D kept in the source part. */
    flattened3d: number;
    /**
     * Shapes drawn with approximate 3D: a lit bevel, an extrusion along the camera's depth and a
     * diagram's spatial camera as a per-shape affine projection. Not Office's 3D renderer.
     */
    approximated3d?: number;
    /** The spatial camera preset the diagram was projected through. */
    camera?: string;
    /** Unsupported fill kinds and approximated path-gradient geometries. */
    approximatedFills: string[];
    /** Text layouts that require unavailable fonts or unsupported typography. */
    approximatedText?: string[];
    unappliedEffects?: string[];
    /** DrawingML transforms the shared resolver cannot apply yet. */
    unappliedColorTransforms?: string[];
}
/** Theme colours the host resolved (`accent1` -> `#4472c4`); unresolved scheme colours are grey. */
export type SchemeColors = Readonly<Record<string, string>>;
export interface SchemeFonts {
    major?: string;
    minor?: string;
}
export declare function colorToCss(color: DrawingColor | undefined, scheme: SchemeColors, report?: SmartArtRenderReport): string | undefined;
/** Render a core `DiagramDrawing` into an `<svg>`: pure DOM construction, no markup injection. */
export declare function renderDiagramDrawing(doc: Document, drawing: DiagramDrawing, scheme?: SchemeColors, fonts?: SchemeFonts, resolvePicture?: DiagramPictureResolver): {
    svg: SVGSVGElement;
    report: SmartArtRenderReport;
};
