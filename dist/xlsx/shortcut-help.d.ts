/** The keyboard shortcut help dialog (Ctrl+/ or F1): the global map plus every command's shortcut. */
import type { EditorContext } from 'ooxml-core/xlsx/ui';
export interface ShortcutRow {
    label: string;
    keys: string;
}
/** Rows in display order: the global shortcuts, then commands that declare their own (grid keys). */
export declare function shortcutRows(ctx: EditorContext, mac?: boolean): ShortcutRow[];
export interface ShortcutHelp {
    readonly element: HTMLElement;
    readonly isOpen: boolean;
    open(): void;
    close(): void;
}
export declare function createShortcutHelp(ctx: EditorContext, onClose: () => void): ShortcutHelp;
