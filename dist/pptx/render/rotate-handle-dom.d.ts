import type { HandlePlacementRect } from './rotate-handle-placement.js';
/** The full interactive rectangle includes an explicitly marked hit extension. */
export declare function rotateHandleHitRect(element: HTMLElement): HandlePlacementRect;
export declare function rotateHandleAncestors(button: HTMLElement): HTMLElement[];
/** Rectangular overflow clips are intersected without changing slide layout. */
export declare function rotateHandleClipBounds(button: HTMLElement, ancestors: HTMLElement[]): HandlePlacementRect;
/** Map a parent-local displacement to the screen (translations are irrelevant). */
export declare function rotateHandleParentMatrix(button: HTMLElement, ancestors: HTMLElement[]): DOMMatrix | null;
//# sourceMappingURL=rotate-handle-dom.d.ts.map