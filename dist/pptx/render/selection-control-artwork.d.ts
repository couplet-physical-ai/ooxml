/** Opt-in artwork tokens. Defaults belong to each binding, not the theme root. */
export declare const SELECTION_CONTROL_CSS_VARS: {
    readonly cornerSize: '--pptx-selection-corner-size';
    readonly cornerRadius: '--pptx-selection-corner-radius';
    readonly edgeLength: '--pptx-selection-edge-length';
    readonly edgeThickness: '--pptx-selection-edge-thickness';
    readonly edgeRadius: '--pptx-selection-edge-radius';
    readonly handleFill: '--pptx-selection-handle-fill';
    readonly handleBorderColor: '--pptx-selection-handle-border-color';
    readonly outlineColor: '--pptx-selection-outline-color';
    readonly rotateSize: '--pptx-selection-rotate-size';
    readonly rotateFill: '--pptx-selection-rotate-fill';
    readonly rotateForeground: '--pptx-selection-rotate-foreground';
};
export type SelectionControlArtworkKind = 'corner' | 'horizontal-edge' | 'vertical-edge' | 'rotate';
/** Existing binding values, including responsive CSS fallbacks when needed. */
export interface SelectionControlArtworkDefaults {
    /** Positive screen-pixel lengths. Numbers mean px; strings may use local var(). */
    width: number | string;
    height: number | string;
    /** Local CSS radius, like the binding's existing border and shadow styling. */
    radius: string;
    fill: string;
    borderColor: string;
    foreground?: string;
}
/**
 * Style a centered, aria-hidden artwork child, not the interactive hit region.
 * Callers retain their existing border width, shadow, anchors, hit padding and
 * neighbor partition. Frame dimensions never shrink below the binding default;
 * larger artwork grows the frame, while the existing partition still owns hits.
 * Center that frame on its anchor; fixed offsets for half the OLD width/height
 * would shift a growing control. Radius/borders/shadows keep local CSS units.
 *
 * inverseScale converts screen lengths to the binding's coordinate space. Use
 * 1 for an unscaled overlay or a button already inverse-scaled as a whole.
 * Defaults are trusted binding constants. var() falls back only for omitted
 * tokens; the helper does not read or sanitize arbitrary inherited CSS values.
 */
export declare function getSelectionControlArtworkStyle(kind: SelectionControlArtworkKind, defaults: SelectionControlArtworkDefaults, inverseScale?: number): {
    frame: {
        width: string;
        height: string;
    };
    artwork: {
        position: 'absolute';
        left: string;
        top: string;
        transform: string;
        pointerEvents: 'none';
        width: string;
        height: string;
        borderRadius: string;
        background: string;
        borderColor: string;
        color?: string | undefined;
    };
};
/** Shared by the selection outline and the binding's existing Rotate stem. */
export declare function getSelectionOutlineColor(fallback: string): string;
//# sourceMappingURL=selection-control-artwork.d.ts.map