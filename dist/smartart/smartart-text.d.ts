import type { DiagramDrawingShape } from 'ooxml-core/diagram';
import { type SchemeColors, type SchemeFonts, type SmartArtRenderReport } from './smartart-svg.js';
/** Paint every paragraph and run, retaining authored styles instead of flattening to one label. */
export declare function diagramTextElement(doc: Document, shape: DiagramDrawingShape, scheme: SchemeColors, fonts: SchemeFonts, report: SmartArtRenderReport): SVGElement;
