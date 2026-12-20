import { type InkPen } from 'ooxml-core/drawingml';
import { type InkPensLabels } from './pen-labels.js';
import type { InkCanvasTool } from './ink-canvas.js';
/**
 * The Draw tab's state, shared by Word and Excel: the tool (Select, Lasso Select, Eraser or a pen
 * of the gallery), the pen gallery, Draw with Touch and the ruler. DOM-free; each product's ribbon renders
 * it and its drawing surface reads `canvasTool`.
 */
export type DrawTool = 'select' | 'lasso' | 'eraser' | 'pen';
export interface DrawStateSnapshot {
    tool: DrawTool;
    pens: readonly InkPen[];
    /** Index of the pen in `pens` the next stroke draws with. */
    pen: number;
    touch: boolean;
    /** The ruler stencil is shown on the drawing surface. */
    ruler: boolean;
}
export declare class DrawState {
    #private;
    get snapshot(): DrawStateSnapshot;
    /** The pen the next stroke draws with. */
    get pen(): InkPen;
    /** The tool the drawing surface captures the pointer for ('' lets the pointer through). */
    get canvasTool(): InkCanvasTool;
    onChange(listener: () => void): () => void;
    setTool(tool: DrawTool): void;
    /** Picks a pen of the gallery, which turns drawing on (a second pick of it keeps it on). */
    selectPen(index: number): void;
    /** Add Pen: a copy of the current pen at the end of the gallery, picked. */
    addPen(kind?: InkPen['kind']): boolean;
    removePen(index: number): void;
    /** Recolours or resizes the current pen. */
    updatePen(change: Partial<Pick<InkPen, 'color' | 'width'>>): void;
    setTouch(on: boolean): void;
    /** Shows or hides the ruler; it stays where it was left while hidden. */
    setRuler(on: boolean): void;
}
/** The pen strip's texts in the product's language (`t` translates English). */
export declare function inkPensLabels(t: (text: string) => string, locale?: string): InkPensLabels;
