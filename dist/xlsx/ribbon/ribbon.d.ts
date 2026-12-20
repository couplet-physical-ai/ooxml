/**
 * The ribbon renderer: the registered tabs (contextual ones only while their test passes), one panel per
 * tab with labelled groups and dialog launchers, KeyTips, hidden actions and overflow folding. The tab
 * row, File button, collapse and peek belong to the shared `office-ui-ribbon`. Structure and look follow docx-viewer's ribbon.ts.
 */
import { type RibbonAddInTab } from '../../ribbon/add-in-tabs.js';
import { type EditorContext } from 'ooxml-core/xlsx/ui';
export interface RibbonHandlers {
    openBackstage(): void;
    isHidden(id: string): boolean;
    /** The native tabs the host removed (`customization.ribbon.hiddenTabs`), `file` included. */
    hiddenTabs?(): ReadonlySet<string>;
}
export interface Ribbon {
    readonly element: HTMLElement;
    /** Re-reads every control state (enabled, pressed, values) and the contextual tabs. */
    refresh(): void;
    /** Re-applies the tabs the host removed (`customization.ribbon.hiddenTabs`). */
    applyHiddenTabs(): void;
    /** Rebuilds all tabs (after a locale change or newly registered tabs). */
    rebuild(): void;
    selectTab(id: string): void;
    /** Tabs a host adds after Excel's own (`ribbonAddIns` of the editor). */
    setAddIns(tabs: readonly RibbonAddInTab[]): void;
    activeTab(): string | undefined;
    /** Alt / F10: focus the selected tab and show the tab KeyTips. */
    showKeyTips(): void;
    focus(): void;
    /** Follows tab registrations and panel sizes; tabs registered while away are built now. */
    connect(): void;
    /** Lets go of everything outside the ribbon, so a removed editor can be collected. */
    disconnect(): void;
}
export declare function createRibbon(ctx: EditorContext, handlers: RibbonHandlers): Ribbon;
