/**
 * Global keyboard shortcuts. The map only decides which command id (or shell action) a key runs;
 * the behaviour lives in the commands. Grid navigation and in-cell editing keys belong to the grid,
 * which handles them first (a handled event is `defaultPrevented` and left alone here).
 */
import type { EditorContext } from 'ooxml-core/xlsx/ui';
/** `Mod` is Cmd on Apple platforms and Ctrl elsewhere; `code:` matches `KeyboardEvent.code`. */
export type KeySpec = string;
export type ShellAction = 'help' | 'keytips' | 'next-region' | 'previous-region' | 'context-menu';
export interface Shortcut {
    keys: readonly KeySpec[];
    label: string;
    command?: string;
    arg?: unknown;
    action?: ShellAction;
    /** True: also works while typing in a text field (formula bar, dialogs). */
    global?: boolean;
}
/** Excel's shortcuts, mapped to command ids (`file.*` and `sheet.next/previous` are the shell's). */
export declare const SHORTCUTS: readonly Shortcut[];
export interface KeyEventLike {
    key: string;
    code?: string;
    ctrlKey: boolean;
    metaKey: boolean;
    altKey: boolean;
    shiftKey: boolean;
}
export declare function isMacPlatform(): boolean;
/** Exact modifier match: Ctrl on a Mac, or Cmd elsewhere, never satisfies `Mod`. */
export declare function matchesKeys(event: KeyEventLike, spec: KeySpec, mac: boolean): boolean;
/** Human-readable key text (`Ctrl+Shift+L`, `Cmd+S` on a Mac). Legends are not translated. */
export declare function formatKeys(spec: KeySpec, mac: boolean): string;
/** Specs listed in help: the first of each shortcut without `code:` duplicates. */
export declare const displayKeys: (shortcut: Shortcut, mac: boolean) => string[];
export declare function findShortcut(event: KeyEventLike, mac: boolean): Shortcut | undefined;
/**
 * Listens on the host (shadow-tree events bubble to it, retargeted) and runs the map. Returns a
 * disposer.
 */
export declare function installKeyboard(ctx: EditorContext, actions: (action: ShellAction) => void): () => void;
