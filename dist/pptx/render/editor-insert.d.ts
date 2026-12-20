/**
 * editor-insert.ts: Pure factory functions for creating new slide elements.
 *
 * Framework-agnostic: no framework imports. Each factory returns a `PptxElement`
 * with `id: ''` so that the caller's editor state can assign a real id before
 * persisting the element.
 *
 * Default position/size places elements near the slide centre (slides are
 * typically 960 x 540 px in the viewer's coordinate space).
 */
import type { PptxElement, TextPptxElement } from 'ooxml-core/pptx';
import type { CanvasSize } from '../types.js';
/** Resolve the initial visible text for an inserted PowerPoint field. */
export declare function resolveInsertedFieldText(fieldType: string, slideNumber: number, value?: string): string;
/** Create a text-bearing shape containing one OOXML field segment. */
export declare function newFieldElement(fieldType: string, displayText: string, x?: number, y?: number): PptxElement;
/**
 * Create a new text box element with sensible defaults.
 *
 * @param x - Left position in pixels (default: 100).
 * @param y - Top position in pixels (default: 100).
 */
export declare function newTextElement(x?: number, y?: number): TextPptxElement;
/** Position and size in slide coordinates, independent of the viewport zoom. */
export type TextBoxBounds = Pick<TextPptxElement, 'x' | 'y' | 'width' | 'height'>;
/** Clamp both corners to the canvas. A tap uses the normal box at the chosen point. */
export declare function drawnTextBoxBounds(canvas: CanvasSize, start: Pick<TextBoxBounds, 'x' | 'y'>, end: Pick<TextBoxBounds, 'x' | 'y'>, tap: boolean): TextBoxBounds;
/** Insert a text box, opening its blank inline editor when a canvas is attached. */
export declare function insertTextBoxForEditing(element: TextPptxElement, insert: (element: TextPptxElement) => string | null | undefined, enterInlineEdit?: (id: string) => void, bounds?: TextBoxBounds): void;
/**
 * Create a new shape element with sensible defaults.
 *
 * @param shapeType - Preset geometry: `'rect'`, `'ellipse'`, or `'line'`.
 * @param x - Left position in pixels (default: 100).
 * @param y - Top position in pixels (default: 100).
 */
export declare function newShapeElement(shapeType: 'rect' | 'ellipse' | 'line', x?: number, y?: number): PptxElement;
/**
 * Create a new table element with sensible defaults.
 *
 * Produces a `rows x cols` grid of empty cells with equal column widths and
 * a 1 px solid border on every cell edge. The first row is styled as a header
 * (bold, blue background) so the table is immediately recognisable.
 *
 * @param rows - Number of rows (default: 3).
 * @param cols - Number of columns (default: 3).
 * @param x    - Left position in pixels (default: 100).
 * @param y    - Top position in pixels (default: 150).
 */
export declare function newTableElement(rows?: number, cols?: number, x?: number, y?: number): PptxElement;
/**
 * Create a new SmartArt element with sensible defaults.
 *
 * Inserts a `basicBlockList` layout with three placeholder nodes using the
 * `colorful1` palette and `flat` style. The `drawingShapes` field is left
 * undefined so the renderer falls back to its stacked-block view-model,
 * which is always renderable without pre-computed SVG geometry.
 *
 * @param x - Left position in pixels (default: 100).
 * @param y - Top position in pixels (default: 120).
 */
export declare function newSmartArtElement(x?: number, y?: number): PptxElement;
/**
 * Create a new equation element with a simple default OMML expression.
 *
 * Following the React approach the equation is stored as a `shape` element
 * whose single text segment carries an `equationXml` field: the same
 * structure an equation renderer consumes when rendering inline equations
 * within a text paragraph. The OMML payload encodes the expression
 * `E = mc2` as a minimal Office Math Markup Language object tree.
 *
 * @param x - Left position in pixels (default: 100).
 * @param y - Top position in pixels (default: 200).
 */
export declare function newEquationElement(x?: number, y?: number, equation?: {
    omml: Record<string, unknown>;
    label: string;
}): PptxElement;
//# sourceMappingURL=editor-insert.d.ts.map