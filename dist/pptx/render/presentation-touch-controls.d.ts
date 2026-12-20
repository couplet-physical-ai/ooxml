/** State consumed by the touch-only controls shown over a live slide show. */
export interface PresentationTouchControlState {
    previousDisabled: boolean;
    nextDisabled: boolean;
    counterLabel: string;
}
/**
 * Build the stable presentation-control state shared by every UI binding.
 * Empty presentations disable both directions and use the same 0 / 0 label.
 */
export declare function buildPresentationTouchControlState(currentSlideIndex: number, totalSlides: number): PresentationTouchControlState;
//# sourceMappingURL=presentation-touch-controls.d.ts.map