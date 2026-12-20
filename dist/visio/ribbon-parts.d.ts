import { type VisioRibbonAction } from './ribbon-action.js';
/** A shared `office-ui-*` command element with Visio state hooks. */
export type RibbonCommand = HTMLElement & {
    disabled: boolean;
};
/**
 * One ribbon command. `id` is a stable name for state sync and tests; the typed `action` is
 * what runs. Without an action the command is shown, disabled, with `unsupported` explaining
 * what is missing, so the ribbon matches Visio without claiming features it lacks.
 */
export interface CommandSpec {
    id: string;
    label: string;
    icon?: string;
    action?: VisioRibbonAction;
    unsupported?: string;
    /** `large` stacks icon over label; `small` is icon and label in a row; `icon` is icon-only. */
    size?: 'large' | 'small' | 'icon';
    keys?: [aria: string, hint: string];
    pressed?: boolean;
    controls?: string;
    checked?: boolean;
    items?: readonly CommandSpec[];
}
export interface MenuSpec extends CommandSpec {
    items: readonly CommandSpec[];
    /** Split button: the main part runs `action`, the caret opens the menu. */
    split?: boolean;
}
/** A shared `office-ui-button` in Visio's large, small or icon-only size. */
export declare function command(doc: Document, spec: CommandSpec): RibbonCommand;
/**
 * A shared `office-ui-menu-button` (dropdown or split) with typed actions per item. The items are
 * built the first time the menu opens (`ribbon-menu-content.ts`).
 */
export declare function menu(doc: Document, spec: MenuSpec, submenu?: boolean): RibbonCommand;
/** Office's three-row column of small commands, or a row with `horizontal`. */
export declare function stack(doc: Document, children: readonly HTMLElement[], horizontal?: boolean): HTMLElement;
/** A labelled ribbon group; `launcher` shows Visio's dialog launcher, disabled with a reason. */
export declare function group(doc: Document, label: string, children: readonly HTMLElement[], options?: {
    className?: string;
    launcher?: string;
    dialog?: string;
}): HTMLElement;
/** A labelled shared checkbox (Visio's View > Show options). */
export declare function check(doc: Document, spec: CommandSpec): HTMLElement;
/** A shared select shown as Visio's font or size combo. */
export declare function combo(doc: Document, spec: {
    id: string;
    label: string;
    placeholder: string;
    width: number;
    unsupported?: string;
    action?: (value: string) => VisioRibbonAction;
}): HTMLElement;
/** A keyboard-navigable row of groups (the shared `office-ui-toolbar`). */
export declare function commandRow(doc: Document, label: string, children: readonly HTMLElement[]): HTMLElement;
/**
 * A shared `office-ui-context-menu` of typed commands and separators (`'-'`). Items without an
 * action are shown disabled with their reason, as in the ribbon.
 */
export declare function contextMenu(doc: Document, id: string, label: string, items: readonly (CommandSpec | '-')[]): HTMLElement & {
    openAt(x: number, y: number): void;
    close(): void;
    open: boolean;
};
