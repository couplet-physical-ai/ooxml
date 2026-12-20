import type { EditorContext, MenuEntry } from 'ooxml-core/xlsx/ui';
import type { ExcelMenuCommand } from 'ooxml-core/xlsx/ui';
import type { ContextMenuCustomization, ContextMenuKind, ContextMenuModel, ContextMenuRequest } from '../surface-workflows.js';
type Handler = (request: ContextMenuRequest) => boolean | void;
type ItemsHook = (request: ContextMenuRequest) => ContextMenuCustomization | void;
/** Names of the host callbacks a surface-only editor delegates a menu command to. */
export type DelegatedAction = 'onOpenFormatCells';
/** What the editor tells its menus about the host (`surfaceActions`). */
export interface ContextMenuHost {
    /** The host's `onContextMenu`, if installed. */
    handler(): Handler | undefined;
    /** The host's `onContextMenuItems`, if installed. */
    itemsHook?(): ItemsHook | undefined;
    /** Whether the host callback is installed and the workbook can be edited. */
    available(name: DelegatedAction): boolean;
    /** Runs the callback with its request; false when unavailable. */
    delegate(name: DelegatedAction): boolean;
}
/** Registers the host side of the menus of `ctx` (the editor core does this once). */
export declare function provideContextMenuHost(ctx: EditorContext, host: ContextMenuHost): void;
export interface MenuInputs {
    kind: ContextMenuKind;
    /** The sheet a tab menu is for; the active sheet otherwise. */
    sheet: number;
    /** Headers: rows or columns of the selection are hidden (the grid measures it when it can). */
    hiddenInSelection?: boolean;
    /** The tab menu's Rename, when a tab strip is mounted. */
    rename?: () => void;
}
/** The entries of one menu for the current state (what the native menu would offer). */
export declare function menuEntries(ctx: EditorContext, input: MenuInputs): MenuEntry[];
/** Whether an entry can run now in this editor (a command that is not registered cannot). */
export declare function entryEnabled(ctx: EditorContext, entry: MenuEntry): boolean;
/**
 * The menu as data. `build` is called again when an item runs, so a choice is checked against the
 * state at that moment (read-only, protection, selection), not the state the menu was shown in.
 */
export declare function contextMenuModel(ctx: EditorContext, input: MenuInputs, build: () => MenuEntry[]): ContextMenuModel;
/**
 * Offers a menu about to open natively to the host. True when the host took it over (the caller
 * must then not draw its own).
 */
export declare function offerToHost(ctx: EditorContext, input: MenuInputs, build: () => MenuEntry[], x: number, y: number): boolean;
/** What the host did to a native menu: native ids left out and its own items as menu commands. */
export interface NativeMenuChange {
    hidden: ReadonlySet<string>;
    commands: ExcelMenuCommand[];
}
/**
 * Asks the host's `onContextMenuItems` how to filter and extend the native menu about to open.
 * Host items are disabled when their `enabled` says so or they need edit rights in a read-only
 * workbook, and both are checked again when one runs.
 */
export declare function nativeMenuChange(ctx: EditorContext, input: MenuInputs, build: () => MenuEntry[], x: number, y: number): NativeMenuChange;
export {};
