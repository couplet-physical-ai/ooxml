/**
 * PowerPoint's Ribbon Display Options: how much of the ribbon stays on screen. The three modes
 * and their order are PowerPoint's own menu (Full-screen mode, Show tabs only, Always show
 * Ribbon). Pure, so every binding draws the same thing from the same decision.
 */
/**
 * - `always`: tabs and commands stay docked above the slide.
 * - `tabs`: only the tab row shows; choosing a tab lays its commands over the slide until a
 *   press elsewhere or Escape.
 * - `fullScreen`: the title bar and the ribbon leave; a slim strip at the top brings the ribbon
 *   back over the slide for one command.
 */
export type RibbonDisplayMode = 'always' | 'tabs' | 'fullScreen';
/** The modes in the order PowerPoint lists them. */
export declare const RIBBON_DISPLAY_MODES: readonly RibbonDisplayMode[];
export declare const DEFAULT_RIBBON_DISPLAY_MODE: RibbonDisplayMode;
/** Translation key of the menu button itself. */
export declare const RIBBON_DISPLAY_OPTIONS_LABEL_KEY = "pptx.ribbon.displayOptions";
/** Translation key of the strip that brings the ribbon back in full-screen mode. */
export declare const RIBBON_DISPLAY_REVEAL_LABEL_KEY = "pptx.ribbon.showRibbon";
/** Translation key of the fourth menu entry when the Quick Access Toolbar is hidden. */
export declare const RIBBON_DISPLAY_SHOW_QAT_LABEL_KEY = "pptx.options.quickAccess.show";
/** Translation key of the fourth menu entry when the Quick Access Toolbar is shown. */
export declare const RIBBON_DISPLAY_HIDE_QAT_LABEL_KEY = "pptx.ribbon.display.hideQuickAccess";
/** A host value (an option, a stored preference) as a mode; anything else is the default. */
export declare function normalizeRibbonDisplayMode(value: unknown): RibbonDisplayMode;
export interface RibbonDisplayMenuItem {
    mode: RibbonDisplayMode;
    labelKey: string;
    checked: boolean;
}
/** The Ribbon Display Options menu, one radio item per mode. */
export declare function ribbonDisplayMenu(current: RibbonDisplayMode): RibbonDisplayMenuItem[];
/** PowerPoint's fourth Ribbon Display Options menu entry (Show/Hide Quick Access Toolbar). */
export interface RibbonDisplayQuickAccessItem {
    /** Current Quick Access Toolbar visibility (`Options > Quick Access Toolbar > Show`). */
    visible: boolean;
    /** Translation key: "Hide Quick Access Toolbar" when visible, "Show Quick Access Toolbar" when hidden. */
    labelKey: string;
}
/** Build the fourth Ribbon Display Options menu entry from the current QAT visibility. */
export declare function ribbonDisplayQuickAccessItem(visible: boolean): RibbonDisplayQuickAccessItem;
/**
 * Ctrl+F1 and a double click on a tab, as in PowerPoint: they switch between the docked ribbon
 * and the tab row; from full-screen mode they return to the docked ribbon.
 */
export declare function toggleRibbonCollapsed(mode: RibbonDisplayMode): RibbonDisplayMode;
export interface RibbonDisplayLayout {
    /** The title bar above the ribbon shows. */
    titleBar: boolean;
    /** The tab row (and the command row above it) shows. */
    tabs: boolean;
    /** The active tab's commands: in the layout, laid over the slide, or not shown. */
    commands: 'docked' | 'overlay' | 'hidden';
    /** The slim strip that brings the ribbon back shows (full-screen mode, nothing peeked). */
    reveal: boolean;
}
/**
 * What a binding draws for `mode`. `peek` is true while the user has called the commands up
 * temporarily: by choosing a tab in `tabs`, or by pressing the reveal strip in `fullScreen`.
 */
export declare function ribbonDisplayLayout(mode: RibbonDisplayMode, peek: boolean): RibbonDisplayLayout;
/**
 * Whether a click event inside a peeked ribbon executed a command (and should therefore put the
 * peeked ribbon away, as in PowerPoint).
 *
 * Returns false for tab-row presses, Ribbon Display Options chrome, disabled controls, inputs or
 * selects, and dropdown/popover triggers (`aria-haspopup` / `aria-expanded`), which open a menu
 * so the user can pick a command next. Walks `composedPath()` so buttons inside `pptx-ui-ribbon-*`
 * shadow roots behave identically to native buttons.
 */
export declare function isRibbonCommandClick(event: Event): boolean;
/**
 * Whether a `change` event inside a peeked ribbon came from a command select (e.g. font family or
 * font size) and should put the peeked ribbon away.
 */
export declare function isRibbonCommandChange(event: Event): boolean;
//# sourceMappingURL=ribbon-display.d.ts.map