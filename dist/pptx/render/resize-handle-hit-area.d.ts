import type { ResizeHandleId } from './element-interaction.js';
type HitAreaStyle = Partial<Record<'top' | 'right' | 'bottom' | 'left', string>> & {
    position: 'absolute';
    pointerEvents: 'auto';
    inset: string;
};
/**
 * Bound an invisible resize target halfway toward its neighboring anchors.
 * The visible, focusable button stays pointer-events:none; this child owns
 * presses and bubbles them to its existing button handlers. Outward padding
 * stays intact, and targets only share space when their usual areas overlap.
 *
 * Inherit selection width/height in the button's coordinate space. React's
 * inverse-scaled buttons also inherit --pptx-handle-inverse-scale; other
 * bindings leave it at 1. The default -1px inset includes a button's border;
 * an expanded target can override --pptx-handle-hit-inset without changing
 * the partition. CSS keeps these bounds live during zoom and resize previews.
 */
export declare function getResizeHandleHitAreaStyle(handle: ResizeHandleId): HitAreaStyle;
export {};
//# sourceMappingURL=resize-handle-hit-area.d.ts.map