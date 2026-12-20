/**
 * The slide sorter's per-tile right-click menu: one command list behind all
 * five bindings.
 *
 * React offered Copy, Paste, Duplicate, Hide/Show and Delete (with a count
 * suffix on a multi-selection, under `pptx.slideSorter.contextMenu.*`); Vue,
 * Angular and Svelte offered Duplicate, Hide/Show and Delete under
 * `pptx.slideMenu.*`; Vanilla had no menu, only inline per-card buttons. The
 * canonical menu is React's, because PowerPoint's own sorter menu carries
 * Copy and Paste, with one change: Hide and Show are a single toggle entry,
 * exactly like the slide rail menu, instead of two entries on a mixed
 * selection.
 *
 * @module render/slide-sorter-context-menu
 */
/** Every command the sorter menu can offer. */
export type SlideSorterContextMenuCommandId = 'copy' | 'paste' | 'duplicate' | 'toggle-hidden' | 'delete';
/** One rendered entry. */
export interface SlideSorterContextMenuEntry {
    id: SlideSorterContextMenuCommandId;
    /** i18n key; the binding translates it with its own translator. */
    labelKey: string;
    /** Append " (n)" to the translated label when more than one slide is selected. */
    countSuffix: boolean;
    separatorBefore?: boolean;
    disabled?: boolean;
}
/** What the menu is being opened over. */
export interface SlideSorterContextMenuContext {
    /** How many slides are selected; the right-clicked one counts even alone. */
    selectedCount: number;
    /** A slide has been copied in this sorter session. */
    hasClipboard: boolean;
    hasHiddenInSelection: boolean;
    hasVisibleInSelection: boolean;
    /** Deleting every slide is not allowed; disables Delete when it would. */
    wouldDeleteAllSlides: boolean;
    /** False when the host switched copying off (`capabilities.copy`): Copy is left out. */
    canCopy?: boolean | undefined;
}
/** The i18n keys, exported so tests and bindings never respell them. */
export declare const SLIDE_SORTER_MENU_LABEL_KEYS: {
    readonly copy: 'pptx.slideSorter.contextMenu.copy';
    readonly paste: 'pptx.slideSorter.contextMenu.paste';
    readonly duplicate: 'pptx.slideSorter.contextMenu.duplicate';
    readonly hide: 'pptx.slideSorter.contextMenu.hideSlides';
    readonly show: 'pptx.slideSorter.contextMenu.showSlides';
    readonly delete: 'pptx.slideSorter.contextMenu.delete';
};
/**
 * The sorter menu for `context`, in order: Copy (unless copying is off);
 * Paste (only while something is copied); Duplicate; Hide/Show; Delete. "Show"
 * appears only when every selected slide is already hidden, matching the
 * rail's toggle.
 */
export declare function buildSlideSorterContextMenuEntries(context: SlideSorterContextMenuContext): SlideSorterContextMenuEntry[];
/** The label to show for `entry`: the translation plus the selection-count suffix. */
export declare function slideSorterContextMenuLabel(translated: string, entry: Pick<SlideSorterContextMenuEntry, 'countSuffix'>, selectedCount: number): string;
/**
 * Resolve slide identities to current positions in deck order. Used for sorter
 * selection; paste itself uses the retained snapshots and destination in the
 * shared sorter state, so deleting a copied source does not empty the clipboard.
 */
export declare function slideSorterPasteIndexes(clipboardSlideIds: readonly string[], slides: readonly {
    id: string;
}[]): number[];
/** The slide rail's persistent action row: Add Slide, and nothing else. */
export declare const SLIDE_RAIL_FOOTER_ACTIONS: readonly [{
    readonly id: 'add-slide';
    readonly labelKey: 'pptx.sections.addSlide';
}];
//# sourceMappingURL=slide-sorter-context-menu.d.ts.map