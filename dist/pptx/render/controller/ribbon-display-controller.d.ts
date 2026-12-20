/**
 * PowerPoint's Ribbon Display Options as one state owner for every binding: the mode (Always
 * show Ribbon, Show tabs only, Full-screen mode), the temporary peek that lays the commands
 * over the slide, the menu, and Options > General > "Collapse the ribbon automatically".
 *
 * A binding keeps one controller per viewer (it must outlive a ribbon rebuild), reads
 * `getSnapshot()` through its store adapter and maps `layout` onto its template:
 *
 *  - `layout.titleBar` false: hide the title bar;
 *  - `layout.tabs` false: hide the tab row and the command row above it;
 *  - `layout.commands`: `docked` (in the layout), `overlay` (absolutely positioned over the
 *    slide, below the tab row) or `hidden`;
 *  - `layout.reveal`: draw the slim strip that calls `reveal()`.
 *
 * It forwards four user gestures: a tab click (`tabChosen`), a double click on a tab
 * (`toggleCollapsed`), a press outside the ribbon (`dismiss`) and key presses
 * (`handleKeydown`: Ctrl+F1 and Escape).
 *
 * @module render/controller/ribbon-display-controller
 */
import type { RibbonDisplayLayout, RibbonDisplayMenuItem, RibbonDisplayMode, RibbonDisplayQuickAccessItem } from '../ribbon-display.js';
import type { PptxController } from './controller.js';
/**
 * Viewports this short collapse the ribbon to its tab row while "Collapse the ribbon
 * automatically" is on, the same height the Word and Excel ribbons use.
 */
export declare const RIBBON_AUTO_COLLAPSE_MEDIA = "(max-height: 500px)";
export interface RibbonDisplayState {
    /** The mode the user or the host chose. */
    readonly mode: RibbonDisplayMode;
    /**
     * The mode drawn. It differs from `mode` only while the ribbon is collapsed automatically:
     * then `mode` is `always` and this is `tabs`.
     */
    readonly effectiveMode: RibbonDisplayMode;
    /** The commands are called up temporarily (a tab in `tabs`, the strip in `fullScreen`). */
    readonly peek: boolean;
    /** The Ribbon Display Options menu is open. */
    readonly menuOpen: boolean;
    /** What to draw for `effectiveMode` and `peek`. */
    readonly layout: RibbonDisplayLayout;
    /** The menu's radio items, the drawn mode checked. */
    readonly menu: readonly RibbonDisplayMenuItem[];
    /**
     * PowerPoint's fourth menu entry ("Show/Hide Quick Access Toolbar"), or `null` when the host
     * removed the Quick Access Toolbar panel.
     */
    readonly quickAccessItem: RibbonDisplayQuickAccessItem | null;
}
export interface RibbonDisplayControllerOptions {
    /** The host's `ribbonDisplay` value; anything unknown is `always`. */
    initial?: unknown;
    /** The user picked a mode (menu, Ctrl+F1, double click on a tab). Not called for `setMode`. */
    onChange?: ((mode: RibbonDisplayMode) => void) | undefined;
    /** Initial Quick Access Toolbar visibility (Options > Quick Access Toolbar > Show). */
    quickAccessVisible?: boolean | undefined;
    /** Whether the host allows the Quick Access Toolbar (`quickAccessToolbar` panel visible). */
    quickAccessAvailable?: boolean | undefined;
    /** Called when the user toggles Quick Access Toolbar from the Ribbon Display Options menu. */
    onQuickAccessVisibleChange?: ((visible: boolean) => void) | undefined;
}
/** The part of a keyboard event the controller reads. */
export interface RibbonDisplayKey {
    readonly key: string;
    readonly ctrlKey: boolean;
    preventDefault(): void;
}
export interface RibbonDisplayController extends PptxController<RibbonDisplayState> {
    /** Set the mode from the host (an option, a prop, a stored value); `onChange` is not called. */
    setMode(mode: unknown): void;
    /** The user picked `mode` in the menu: applies it, closes the menu and calls `onChange`. */
    choose(mode: RibbonDisplayMode): void;
    /** Ctrl+F1 and a double click on a tab: switch between the docked ribbon and the tab row. */
    toggleCollapsed(): void;
    /** A tab was chosen; pass its id. `file` opens the backstage and never peeks. */
    tabChosen(tab: string): void;
    /** The strip of full-screen mode was pressed: bring the ribbon back over the slide. */
    reveal(): void;
    /** A press outside the ribbon, or Escape: put the peeked commands and the menu away. */
    dismiss(): void;
    /** A command ran inside a peeked ribbon: put the peeked commands away (no-op when docked). */
    commandExecuted(): void;
    setMenuOpen(open: boolean): void;
    toggleMenu(): void;
    /** Sync Options > Quick Access Toolbar > Show into the fourth menu entry. */
    setQuickAccessVisible(visible: boolean): void;
    /** Whether the host allows the Quick Access Toolbar (`quickAccessToolbar` panel visible). */
    setQuickAccessAvailable(available: boolean): void;
    /** The user chose the fourth menu entry: flips QAT visibility, closes menu and notifies host. */
    toggleQuickAccess(): void;
    /** Options > General > "Collapse the ribbon automatically". */
    setAutoCollapse(enabled: boolean): void;
    /** Whether the viewport matches {@link RIBBON_AUTO_COLLAPSE_MEDIA}. */
    setShortViewport(short: boolean): void;
    /** Ctrl+F1 toggles, Escape dismisses. Returns true when the key was used. */
    handleKeydown(event: RibbonDisplayKey): boolean;
}
export declare function createRibbonDisplayController(options?: RibbonDisplayControllerOptions): RibbonDisplayController;
//# sourceMappingURL=ribbon-display-controller.d.ts.map