/**
 * Central keyboard shortcut registry. Each shortcut has a stable id, one or more key specs, a
 * localized label and a command. The registry only decides *which* shortcut an event triggers;
 * the commands themselves dispatch through the editor's existing command runners
 * (see keyboard-actions.ts). ProseMirror's own formatting keymap is not duplicated here.
 */
import type { LocalizationKey } from './localization.js';
/**
 * Key spec grammar: modifiers joined with `+` then a key name, e.g. `Mod+F`, `Shift+F6`, `Escape`.
 * `Mod` is Cmd on Apple platforms and Ctrl elsewhere. A bare `Alt` means "tap Alt on its own".
 */
export type KeySpec = string;
export interface KeyEventLike {
    key: string;
    ctrlKey: boolean;
    metaKey: boolean;
    altKey: boolean;
    shiftKey: boolean;
}
export interface ShortcutContext {
    readOnly: boolean;
    mac: boolean;
    /** Shortcuts a host capability turned off; they are swallowed (`blocked`), never run. */
    disabled?: ReadonlySet<string>;
}
export type ShortcutId = 'find' | 'replace' | 'add-comment' | 'save' | 'print' | 'next-region' | 'previous-region' | 'focus-ribbon' | 'context-menu' | 'escape' | 'help';
export interface Shortcut {
    id: ShortcutId;
    keys: readonly KeySpec[];
    label: LocalizationKey;
    /** Editing shortcuts are blocked while the editor is read-only. */
    editing: boolean;
    /** This key is documented for Windows and not registered on Apple platforms. */
    nonAppleOnly?: true;
    /** Return `false` to report the event as not handled (it is then left untouched). */
    run(): boolean | void;
}
/** What each shortcut does; supplied by the editor so this module stays free of editor state. */
export interface ShortcutActions {
    find(): void;
    replace(): void;
    addComment(): boolean;
    save(): void;
    print(): void;
    moveRegion(direction: 1 | -1): void;
    focusRibbon(): void;
    contextMenu(): void;
    escape(): boolean;
    help(): void;
}
/** Whether the platform uses Cmd (not Ctrl) as the primary modifier. */
export declare function isMacPlatform(): boolean;
/** Exact modifier match: Ctrl on a Mac, or Cmd elsewhere, never satisfies `Mod`. */
export declare function matchesKeys(event: KeyEventLike, spec: KeySpec, mac: boolean): boolean;
/** Human-readable key text, e.g. `Ctrl+F` or `⌘F`. Key names are not localized (they are legends). */
export declare function formatKeys(spec: KeySpec, mac: boolean): string;
export type DispatchResult = 'ran' | 'blocked' | 'ignored';
export interface ShortcutRegistry {
    readonly shortcuts: readonly Shortcut[];
    /** `blocked` means the shortcut matched but is disabled (read-only); the caller may swallow it. */
    dispatch(event: KeyEventLike, context: ShortcutContext): DispatchResult;
    /** A lone Alt press-and-release (non-Apple platforms), which focuses the ribbon. */
    dispatchAltTap(context: ShortcutContext): DispatchResult;
    /** Key text for the shortcut's first spec, for menus and help. */
    keysFor(id: ShortcutId, mac: boolean): string[];
}
export declare function createShortcutRegistry(actions: ShortcutActions): ShortcutRegistry;
/**
 * Listens for keydown on `host` (events from the shadow tree bubble to it) and runs the registry.
 * Events a deeper handler already consumed (`defaultPrevented`, e.g. ProseMirror's own keymap) are
 * left alone. Returns a disposer.
 */
export declare function installKeyboard(host: HTMLElement, registry: ShortcutRegistry, context: () => ShortcutContext): () => void;
