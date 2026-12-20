import { type DrawingObject, type ShapeNode } from 'ooxml-core/xlsx';
import type { GridView } from './grid-view.js';
/** A real button gives mouse, touch and keyboard the same activation path.
 * Never dispatch from a pointerdown, a selection change or a synthetic click. */
export declare function macroButton(view: GridView, node: HTMLElement, drawing: DrawingObject, name: string | null, label: string, member?: ShapeNode): HTMLButtonElement;
export declare function paintDrawingMacro(view: GridView, node: HTMLElement, drawing: DrawingObject, name: string, target?: {
    member: ShapeNode;
    slot: SVGForeignObjectElement;
}): HTMLButtonElement;
