/** How a dense panel's sections are arranged at the current viewport width. */
export type SectionLayoutMode = 'side-by-side' | 'stacked-accordion';
/**
 * `sectionCount` is the number of independently-labelled sections/cards the
 * panel would otherwise show side by side or as separate columns (e.g. the
 * Options dialog's tab list, or the chart editor's option cards). Below three
 * sections, stacking alone (no accordion collapsing) keeps everything
 * reachable without adding an extra expand/collapse step for content that
 * would already fit one screen's worth of scrolling.
 */
export interface SectionLayoutPlan {
    mode: SectionLayoutMode;
    /** Stack sections in a single column instead of N side-by-side columns. */
    stacked: boolean;
    /** Collapse each section to a closed accordion item, expand on demand. */
    collapsible: boolean;
}
/** Decide how a dense panel with `sectionCount` sections should lay out at `width`. */
export declare function getSectionLayoutPlan(width: number, sectionCount: number): SectionLayoutPlan;
//# sourceMappingURL=dense-panel-sections.d.ts.map