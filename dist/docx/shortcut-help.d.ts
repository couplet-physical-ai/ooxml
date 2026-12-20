import { type ShortcutRegistry } from './keyboard.js';
import { type EditorLocale, type LocalizationKey } from './localization.js';
export interface ShortcutRow {
    keys: string;
    label: LocalizationKey;
}
/** Only bindings that exist in the editor's keymap are listed, grouped by action. */
export declare function editorShortcutRows(mac: boolean, bindings?: Record<string, unknown>): ShortcutRow[];
/** Word's field keys: Update Field, Toggle Field Codes, Lock, Unlock and Unlink Fields. */
export declare function fieldShortcutRows(mac: boolean): ShortcutRow[];
/** The rows of the shortcut help; `disabled` (shortcuts a host capability turned off) are left out. */
export declare function shortcutRows(registry: ShortcutRegistry, mac: boolean, disabled?: ReadonlySet<string>): ShortcutRow[];
export interface ShortcutHelp {
    element: HTMLElement;
    readonly isOpen: boolean;
    open(rows: ShortcutRow[], locale: EditorLocale): void;
    close(): void;
}
export declare function createShortcutHelp(onClose: () => void): ShortcutHelp;
