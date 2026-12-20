/**
 * The slides pane's per-thumbnail right-click menu: one command list behind
 * all five bindings.
 *
 * Every binding had, at best, a Duplicate/Delete/Hide-Show trio (mostly on a
 * separate full-screen sorter overlay, not the always-visible rail); New
 * Slide, Layout and Add Section did not exist on any thumbnail context menu
 * anywhere. Nothing crashed when a binding omitted one: the gap was only ever
 * found by a user who right-clicked expecting PowerPoint's own menu.
 *
 * @module render/slide-pane-context-menu
 */
/** Every command the thumbnail context menu can offer. */
export type SlidePaneContextMenuCommandId = 'new-slide' | 'duplicate' | 'delete' | 'layout' | 'hide' | 'add-section';
/** One rendered entry: a command, plus how it is presented. */
export interface SlidePaneContextMenuEntry {
    id: SlidePaneContextMenuCommandId;
    /** i18n key; the binding translates it with its own translator. */
    labelKey: string;
    /**
     * `{{count}}` in the label when more than one slide is selected ("Delete 3
     * Slides"); the binding interpolates it, this module only says whether to.
     */
    countLabelKey?: string;
    separatorBefore?: boolean;
    disabled?: boolean;
}
/** What the thumbnail menu is being opened over. */
export interface SlidePaneContextMenuContext {
    /** How many slides are selected; the right-clicked one counts even alone. */
    selectedCount: number;
    /** At least one selected slide is currently hidden. */
    hasHiddenInSelection: boolean;
    /** At least one selected slide is currently visible. */
    hasVisibleInSelection: boolean;
    /** Deleting every slide is not allowed; disables Delete when it would. */
    wouldDeleteAllSlides: boolean;
}
/** The i18n key for a command, so a binding never spells one out itself. */
export declare function slidePaneContextMenuLabelKey(id: SlidePaneContextMenuCommandId): string;
/**
 * The thumbnail menu for `context`, in order, separators included: New Slide;
 * Duplicate, Delete; Layout; Hide/Show; Add Section.
 *
 * "Hide"/"Show" is a single toggle entry whose label depends on the
 * selection's current state (all hidden -> "Show"; anything else -> "Hide",
 * matching PowerPoint's own toggle when the selection is mixed).
 */
export declare function buildSlidePaneContextMenuEntries(context: SlidePaneContextMenuContext): SlidePaneContextMenuEntry[];
//# sourceMappingURL=slide-pane-context-menu.d.ts.map