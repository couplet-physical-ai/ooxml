/** Unscaled CSS pixels reserved on each side of the ordinary viewer viewport. */
export type ViewportFitPadding = number | {
    horizontal: number;
    vertical: number;
};
/** Host layout policy, independent of authored slide dimensions and user zoom. */
export interface ViewportFitOptions {
    /** Per-side padding. Omission keeps the binding's existing decorative allowance. */
    fitPadding?: ViewportFitPadding;
    /** Positive fit-factor ceiling; null allows enlargement without a ceiling. */
    maxFitScale?: number | null;
}
export interface ResolvedViewportFitOptions {
    fitPadding: {
        horizontal: number;
        vertical: number;
    };
    maxFitScale: number | null;
}
/** Normalize once for both fit measurement and a binding's physical viewport CSS. */
export declare function resolveViewportFitOptions(options?: ViewportFitOptions, defaults?: Required<ViewportFitOptions>): ResolvedViewportFitOptions;
export interface ViewportFitInput extends ViewportFitOptions {
    viewportWidth: number;
    viewportHeight: number;
    canvasWidth: number;
    canvasHeight: number;
    /** Existing layout reservation, separate from the host's decorative padding. */
    horizontalGutter?: number;
    verticalGutter?: number;
    /** Used until a usable viewport and authored canvas can be measured. */
    fallbackScale?: number;
}
export interface ViewportFitResult {
    scale: number;
    availableWidth: number;
    availableHeight: number;
}
/** Calculate fit only: the user's zoom factor is applied separately by the viewer. */
export declare function calculateViewportFit(input: ViewportFitInput, defaults?: Required<ViewportFitOptions>): ViewportFitResult;
//# sourceMappingURL=viewport-fit.d.ts.map