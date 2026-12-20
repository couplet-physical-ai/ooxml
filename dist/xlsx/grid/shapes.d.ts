import { shapeSvg, type FormControlObject, type DrawingObject, type ShapeNode } from 'ooxml-core/xlsx';
import type { GridView } from './grid-view.js';
/** Paints a shape, connector or group into `node` from its drawing box. */
export declare function paintShape(view: GridView, node: HTMLElement, shape: ShapeNode, box: {
    w: number;
    h: number;
}, idPrefix: string, member?: NonNullable<Parameters<typeof shapeSvg>[3]>['member'], picture?: NonNullable<Parameters<typeof shapeSvg>[3]>['picture'], group?: DrawingObject): void;
/** Paints a form control into `node` from its linked cell, with the drop-down list when open. */
export declare function paintFormControl(view: GridView, node: HTMLElement, control: FormControlObject, box: {
    w: number;
    h: number;
}, open: boolean, preview?: (partName: string) => string | undefined): void;
/**
 * Handles a press on a form control. Returns true when the press hit a part that reacts (so the
 * caller neither selects nor drags the object), false to let the press select and move it.
 */
export declare function pressFormControl(view: GridView, event: PointerEvent, control: FormControlObject, node: HTMLElement, hooks: {
    toggleOpen: (open: boolean) => void;
    isOpen: () => boolean;
    refresh: () => void;
}): boolean;
