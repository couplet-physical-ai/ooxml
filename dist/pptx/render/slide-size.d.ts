/**
 * slide-size.ts: the Design > Slide Size decision function.
 *
 * Framework-agnostic: no React, Vue, Angular, Svelte or DOM imports.
 *
 * ## Why the dimensions, not the `type`, are the source of truth
 *
 * `p:sldSz` carries `@cx`, `@cy` and an optional `@type` (ST_SlideSizeType).
 * It is tempting to treat `@type` as the selection and the dimensions as a
 * derived detail. PowerPoint does the opposite. Measured through COM: a deck
 * whose `p:sldSz` said `type="A4"` while carrying 4:3 dimensions reported
 * `PageSetup.SlideSize = ppSlideSizeCustom`, and the same deck with A4
 * dimensions and NO `@type` at all reported `ppSlideSizeA4Paper`. So every
 * preset below is defined by its EMU pair, and `@type` is written alongside
 * for fidelity only.
 *
 * Each `emuWidth`/`emuHeight` pair here was confirmed by writing it into a
 * real package and asking PowerPoint what preset it saw (the `ppSlideSize*`
 * value in the `comValue` field). Two entries are exceptions and say so.
 */
export type SlideSizeOrientation = 'landscape' | 'portrait';
export interface SlideSizeEmu {
    widthEmu: number;
    heightEmu: number;
    /** ST_SlideSizeType token, or `''` for a size with no preset. */
    type: string;
}
export interface SlideSizePreset {
    /** `p:sldSz/@type` (ST_SlideSizeType). `custom` is the schema default. */
    readonly type: string;
    /** i18n key under `pptx.slideSize.presets`. */
    readonly labelKey: string;
    /** Landscape width in EMU. Portrait swaps the pair. */
    readonly widthEmu: number;
    /** Landscape height in EMU. */
    readonly heightEmu: number;
    /**
     * The `PpSlideSizeType` value PowerPoint reports for these dimensions,
     * or `undefined` where that could not be confirmed.
     */
    readonly comValue?: number;
}
/**
 * The 16 ST_SlideSizeType values, in PowerPoint's own menu order, plus the
 * modern 16:9 default that PowerPoint itself reports as `custom`.
 *
 * `letter` and `overhead` share `screen4x3`'s 10 x 7.5in slide, which is why
 * all three report `ppSlideSizeOnScreen`: PowerPoint sizes the SLIDE, not the
 * paper, and only the paper differs.
 */
export declare const SLIDE_SIZE_PRESETS: readonly SlideSizePreset[];
/** Landscape when width >= height, which is how PowerPoint's toggle reads. */
export declare function slideSizeOrientation(widthEmu: number, heightEmu: number): SlideSizeOrientation;
/**
 * Rotate a size to the requested orientation.
 *
 * PowerPoint's Portrait/Landscape toggle swaps `cx` and `cy` and nothing else,
 * so a portrait A4 deck keeps `type="A4"`.
 */
export declare function withSlideSizeOrientation(size: SlideSizeEmu, orientation: SlideSizeOrientation): SlideSizeEmu;
/**
 * The preset a size matches, ignoring orientation, or `undefined` for a size
 * the user sized by hand.
 *
 * Matching is exact. A tolerance would be worse than useless here: the
 * presets sit as little as 0.5in apart (A4 vs 35mm share a height and differ
 * by 381000 EMU in width), and PowerPoint itself matches exactly.
 */
export declare function matchSlideSizePreset(widthEmu: number, heightEmu: number): SlideSizePreset | undefined;
/** The size a preset produces in the given orientation. */
export declare function slideSizeFromPreset(preset: SlideSizePreset, orientation: SlideSizeOrientation): SlideSizeEmu;
/** The canvas size in CSS pixels a viewer should render an EMU size at. */
export declare function slideSizeToCanvasPx(size: {
    widthEmu: number;
    heightEmu: number;
}): {
    width: number;
    height: number;
};
/** The EMU size a hand-typed pixel canvas size means. */
export declare function slideSizeFromCanvasPx(canvas: {
    width: number;
    height: number;
}): SlideSizeEmu;
export interface SlideSizeSelectionInput {
    /**
     * The EMU size the viewer is holding, if it has one. Present once the deck
     * has loaded (`PptxData.widthEmu`) or the user has picked a preset.
     */
    readonly current?: {
        widthEmu: number;
        heightEmu: number;
        type?: string;
    } | undefined;
    /** The pixel canvas size, which the raw W/H inputs edit directly. */
    readonly canvas: {
        width: number;
        height: number;
    };
}
export interface SlideSizeSelectionDescriptor {
    /** The effective size, in EMU, that a save should persist. */
    readonly size: SlideSizeEmu;
    /** The matching preset, or `undefined` for a custom size. */
    readonly preset: SlideSizePreset | undefined;
    readonly orientation: SlideSizeOrientation;
    /** The canvas size the stage should use for this selection. */
    readonly canvas: {
        width: number;
        height: number;
    };
}
/**
 * The single decision every binding's Slide Size control needs.
 *
 * The EMU size wins whenever it still agrees with the pixel canvas size,
 * because rounding through pixels is lossy: Ledger is 12179300 EMU, which is
 * 1278.5px, and a round-trip through an integer pixel would move it 6350 EMU
 * and cost the deck its `ppSlideSizeLedgerPaper` identity. When the two
 * disagree the user has typed into the raw W/H inputs, and the pixels win.
 */
export declare function resolveSlideSizeSelection(input: SlideSizeSelectionInput): SlideSizeSelectionDescriptor;
/** Desktop PowerPoint allows PageSetup.FirstSlideNumber in this range. */
export declare const MAX_FIRST_SLIDE_NUMBER = 9999;
/** Validate the input without treating a blank, fraction, or exponent as a number. */
export declare function parseFirstSlideNumberInput(raw: string): number | undefined;
//# sourceMappingURL=slide-size.d.ts.map