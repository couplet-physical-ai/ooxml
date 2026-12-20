/**
 * Read the text of a mounted slide as line fragments: each run of words that the browser laid
 * out on one line, with its measured position and width (`Range.getClientRects`). Called while
 * the stage's transforms are neutralised, so the boxes are the untransformed layout and the
 * element's matrix is applied when painting.
 */
import type { PdfFontSet } from 'ooxml-core/pdf/write';
import type { PdfExportDiagnosticCode } from './pdf-export-diagnostics.js';
import type { Matrix, PdfClip, TextItem } from './pdf-vector-display-list.js';
/** Whether `text` needs shaping (joining scripts, combining marks, right-to-left). */
export declare const needsShaping: (text: string) => boolean;
/** The most words read per slide before the whole slide is drawn as a picture. */
export declare const MAX_TEXT_TOKENS = 20000;
/** What measuring one text node found. */
export interface TextNodeResult {
    items: TextItem[];
    tokens: number;
    /** Why the node needs a picture instead (unset when it can be text). */
    raster?: PdfExportDiagnosticCode;
}
export interface TextNodeContext {
    matrix: Matrix;
    clips: readonly PdfClip[];
    alpha: number;
    /** Offset of the stage's top-left corner in viewport px. */
    originX: number;
    originY: number;
    /** Viewport px per stage CSS px. */
    scale: number;
    fonts?: PdfFontSet;
    invisible?: boolean;
}
/** Measure one text node into fragments. */
export declare function measureTextNode(node: Text, style: CSSStyleDeclaration, context: TextNodeContext, tokenBudget: number): TextNodeResult;
//# sourceMappingURL=pdf-vector-text.d.ts.map