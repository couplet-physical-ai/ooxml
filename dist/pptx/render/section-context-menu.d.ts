/**
 * The slides pane's section-header right-click menu: one command list behind
 * all five bindings.
 *
 * React alone offered a popup menu (`pptx.sections.*` keys); Vue, Angular,
 * Svelte and Vanilla rendered hover buttons per header, Vue under a second
 * key namespace (`pptx.sectionList.*`), and Svelte, Vanilla and Angular
 * renamed through `window.prompt`. The canonical behaviour follows PowerPoint:
 * right-click (or the keyboard context-menu key) on a section header opens a
 * menu with Rename, Delete, Move Up, Move Down and Add Section After; Move Up
 * is disabled on the first section and Move Down on the last.
 *
 * @module render/section-context-menu
 */
/** Every command the section menu can offer. */
export type SectionContextMenuCommandId = 'rename' | 'delete' | 'move-up' | 'move-down' | 'add-after';
/** One rendered entry. */
export interface SectionContextMenuEntry {
    id: SectionContextMenuCommandId;
    /** i18n key; the binding translates it with its own translator. */
    labelKey: string;
    separatorBefore?: boolean;
    disabled?: boolean;
}
/** What the menu is being opened over. */
export interface SectionContextMenuContext {
    /** Position of the section among the declared sections. */
    sectionIndex: number;
    /** Number of declared sections. */
    totalSections: number;
}
/** The i18n key for a section command, so a binding never spells one out itself. */
export declare function sectionContextMenuLabelKey(id: SectionContextMenuCommandId): string;
/** The section menu for `context`, in order, separators included. */
export declare function buildSectionContextMenuEntries(context: SectionContextMenuContext): SectionContextMenuEntry[];
/**
 * The slide index a new section starts at when added after a section: the
 * slide following the section's last slide, clamped to the last slide so an
 * "add after" on the final section still splits the deck rather than failing.
 */
export declare function sectionAddAfterSlideIndex(lastSlideIndexOfSection: number | undefined, totalSlides: number): number;
//# sourceMappingURL=section-context-menu.d.ts.map