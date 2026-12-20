import { type EditorContext } from 'ooxml-core/xlsx/ui';
import type { MenuEntry } from 'ooxml-core/xlsx/ui';
import type { ExcelMenuCommand, ExcelMenuContext } from 'ooxml-core/xlsx/ui';
import { type MenuInputs } from './host-api.js';
export interface ContextMenuHandle {
    close(): void;
    readonly element: HTMLElement;
}
export interface OpenMenuOptions {
    onClose?: () => void;
    /** Called after an item ran or the menu was dismissed with Escape/Tab. */
    restoreFocus?: () => void;
    /** Host commands (`contextMenu.extraCommands`) and the context they run with. */
    host?: {
        commands: readonly ExcelMenuCommand[];
        context: ExcelMenuContext;
    };
    /**
     * Lets the host replace this menu (`surfaceActions.onContextMenu`): which menu it is, and how to
     * rebuild its entries when a choice runs.
     */
    offer?: {
        input: MenuInputs;
        build: () => MenuEntry[];
    };
    /**
     * A viewport y the menu's bottom edge sits at when it fits above it, as Excel opens the sheet
     * tab menu above the tab strip rather than over the tab.
     */
    above?: number;
}
/** The menu currently open for a context, if any. */
export declare const currentContextMenu: (ctx: EditorContext) => ContextMenuHandle | undefined;
/** Closes the menu open for a context, if any. */
export declare const closeContextMenu: (ctx: EditorContext) => void;
export declare function openContextMenu(ctx: EditorContext, all: readonly MenuEntry[], x: number, y: number, options?: OpenMenuOptions): ContextMenuHandle;
