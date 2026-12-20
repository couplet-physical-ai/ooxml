export { MIN_TOUCH_TARGET_PX } from '../../../touch-targets.js';
/** The un-adjusted size dense-panel icon/text buttons use above the breakpoint. */
export declare const DEFAULT_DENSE_BUTTON_PX = 28;
/**
 * The minimum width/height (px) a dense-panel button's hit area must have at
 * this viewport width. Below `MOBILE_BREAKPOINT` every dense-panel control is
 * touch-reachable and must clear `MIN_TOUCH_TARGET_PX`; at or above it, the
 * existing compact mouse-sized button is left alone.
 */
export declare function getDensePanelTouchTargetPx(width: number): number;
/** Inline min-width/min-height pair a binding can spread onto a button's style. */
export interface TouchTargetBoxSize {
    minWidth: number;
    minHeight: number;
}
/** Convenience wrapper around {@link getDensePanelTouchTargetPx} for style objects. */
export declare function getDensePanelTouchTargetBox(width: number): TouchTargetBoxSize;
//# sourceMappingURL=touch-target.d.ts.map