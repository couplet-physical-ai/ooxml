/**
 * The slide show dialogs the building blocks never mount (Set Up Slide Show, Custom Shows,
 * Broadcast, the keyboard shortcut help) as action groups over a small port per binding. Settings
 * and show edits are the shared `building-block-show-settings` and `building-block-custom-shows`
 * decisions; the groups add the session's gating and request completion.
 *
 * @module render/building-blocks/groups/show-dialog-groups
 */
import type { PptxCustomShow, PptxPresentationProperties, PptxSlide } from 'ooxml-core/pptx';
import type { BuildingBlockResult } from '../../building-block-actions.js';
import type { CustomShowSlideChoice, CustomShowSummary } from '../../building-block-custom-shows.js';
import type { ShortcutCatalogueEntry } from '../../building-block-show-dialogs.js';
import type { SlideShowSettingsPatch, SlideShowSettingsView } from '../../building-block-show-settings.js';
/** Set Up Slide Show, as a host's own dialog sees it. */
export interface BuildingBlockSetUpSlideShow {
    /** The current settings with every default resolved. */
    current: SlideShowSettingsView;
    /** Store the changed fields (the dialog's OK). Validated; the deck is marked dirty. */
    apply: (patch: SlideShowSettingsPatch) => BuildingBlockResult;
}
/** Custom Shows, as a host's own dialog sees it. Every edit is stored at once. */
export interface BuildingBlockCustomShows {
    shows: CustomShowSummary[];
    /** The deck's slides a show may list, in deck order. */
    slides: CustomShowSlideChoice[];
    /** The show Set Up and the Slide Show tab currently use, or null. */
    activeId: string | null;
    /** Create a show (the active slide when `slideRIds` is omitted is not assumed). */
    create: (name: string, slideRIds?: readonly string[]) => BuildingBlockResult;
    rename: (id: string, name: string) => BuildingBlockResult;
    /** Replace the show's slide list (relationship ids, in show order). */
    setSlides: (id: string, slideRIds: readonly string[]) => BuildingBlockResult;
    copy: (id: string, name?: string) => BuildingBlockResult;
    /** Delete a show; jumps into it are cleared. */
    remove: (id: string) => BuildingBlockResult;
    /** Make `id` the active show and start the slide show from its first slide. */
    start: (id: string) => BuildingBlockResult;
}
export interface BuildingBlockShortcuts {
    /** The shortcut help is open (also toggled by `?` and Ctrl+/). The host renders it. */
    open: boolean;
    setOpen: (open: boolean) => void;
    toggle: () => void;
    /** The keymap as data, in the viewer's current language. */
    catalogue: ShortcutCatalogueEntry[];
}
export interface SetUpSlideShowPort {
    presentationProperties(): PptxPresentationProperties;
    slideCount(): number;
    customShows(): readonly PptxCustomShow[];
    /** Store validated settings and mark the deck dirty (the bundled dialog's OK). */
    save(settings: PptxPresentationProperties): void;
}
export declare const setUpSlideShowGroup: import("../index.js").BuildingBlockActionGroup<"setUpSlideShow", SetUpSlideShowPort>;
export interface CustomShowsPort {
    /**
     * The shows including edits stored in this tick: a binding whose state lands later keeps the
     * last committed list itself, so a rename followed by a slide change builds on the rename.
     */
    customShows(): readonly PptxCustomShow[];
    slides(): readonly PptxSlide[];
    activeId(): string | null;
    /** Store an edit (the slides too when jumps into a removed show were cleared). */
    commit(shows: PptxCustomShow[], slides: PptxSlide[] | undefined): void;
    /** Make `id` the active show and start the slide show from its beginning. */
    start(id: string): void;
}
export declare const customShowsGroup: import("../index.js").BuildingBlockActionGroup<"customShows", CustomShowsPort>;
/** Broadcast cannot be completed by the building blocks; see `BroadcastSupport`. */
export declare const broadcastGroup: import("../index.js").BuildingBlockActionGroup<"broadcast", null>;
export interface ShortcutsPort {
    open(): boolean;
    setOpen(open: boolean): void;
    toggle(): void;
    /** The binding's translator, for the catalogue's descriptions and headings. */
    translate(key: string): string;
}
export declare const shortcutsGroup: import("../index.js").BuildingBlockActionGroup<"shortcuts", ShortcutsPort>;
//# sourceMappingURL=show-dialog-groups.d.ts.map