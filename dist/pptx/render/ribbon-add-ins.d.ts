/**
 * Ribbon add-in tabs for the PowerPoint ribbon: tabs a host adds after Help, as an Office add-in
 * does. The descriptor is the shared one (`ooxml-core/ribbon`), so the tab a host wrote for Word,
 * Excel or Visio works here unchanged. Every binding draws its own tab row, so this module holds
 * what they all need: which tabs show, which one is active, the view the shared
 * `pptx-ui-ribbon-add-in` element paints, and how a command runs.
 */
import { type RibbonAddInTab } from 'ooxml-core/ribbon';
export { RIBBON_ADD_IN_EVENT, type RibbonAddInCommand, type RibbonAddInCommandDetail, type RibbonAddInGroup, type RibbonAddInTab, } from 'ooxml-core/ribbon';
/** Marks an add-in tab's button in a binding's tab row; the value is the tab id. */
export declare const RIBBON_ADD_IN_TAB_ATTR = "data-ribbon-add-in-tab";
/** Tab ids the PowerPoint ribbon uses itself, which an add-in tab can never take. */
export declare const RIBBON_RESERVED_TAB_IDS: readonly string[];
/** The add-in tabs the ribbon shows, in order (no empty, repeated or built-in id). */
export declare function visibleRibbonAddIns(tabs: readonly RibbonAddInTab[] | null | undefined): RibbonAddInTab[];
/** The visible add-in tab with this id, if any. */
export declare function findRibbonAddIn(id: string | null | undefined, tabs: readonly RibbonAddInTab[] | null | undefined): RibbonAddInTab | undefined;
/**
 * The tab to show: `active` unless it is an add-in tab the host has since removed, in which case
 * the ribbon falls back (to Home), as it does for a contextual tab whose selection went away.
 * `known` are the ids the binding already understands (its fixed and contextual tabs).
 */
export declare function resolveActiveRibbonAddIn<T extends string>(active: string, tabs: readonly RibbonAddInTab[] | null | undefined, known: (id: string) => boolean, fallback: T): string | T;
/** One command as the keyed ribbon section draws it. */
export interface RibbonAddInCommandView {
    id: string;
    label: string;
    title: string;
    icon: string;
    disabled: boolean;
    compact?: boolean;
    column?: number;
}
export interface RibbonAddInGroupView {
    id: string;
    label: string;
    commands: RibbonAddInCommandView[];
}
/** The id a command carries in the ribbon markup: namespaced, so it never meets a built-in id. */
export declare function ribbonAddInControlId(tab: string, command: string): string;
/**
 * The groups of an add-in tab for `pptx-ui-ribbon-section`. Large commands stand alone; small
 * ones fill columns of three. The PowerPoint ribbon section has no drop-down, so a command with
 * `items` is drawn as its items, as small commands, each titled with the parent's label.
 */
export declare function ribbonAddInGroupViews(tab: RibbonAddInTab): RibbonAddInGroupView[];
/**
 * Runs the add-in command behind a control id from the ribbon markup: calls its `run` callback
 * and dispatches the bubbling, composed `office-ribbon-add-in` event from `target`. Returns false
 * for an unknown or disabled command, which does nothing.
 */
export declare function runRibbonAddInCommand(target: EventTarget, tab: RibbonAddInTab, controlId: string): boolean;
//# sourceMappingURL=ribbon-add-ins.d.ts.map