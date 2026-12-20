import { type QuickAccessPreferences } from '../chrome/quick-access.js';
import type { FileCommand } from './file-commands.js';
export type SaveState = 'saved' | 'dirty' | 'saving' | 'saved-local';
export interface TitleBarHandlers {
    fileCommand(command: FileCommand): void;
    history(key: 'undo' | 'redo'): void;
    /** The ribbon root, searched by the "Tell me" box for runnable commands. */
    ribbon(): HTMLElement | undefined;
}
export interface TitleBar {
    element: HTMLElement;
    quickAccessRow: HTMLElement;
    setFileName(name: string): void;
    /** `detail` replaces the state's text while saving (the progress of an upload). */
    setSaveState(state: SaveState, detail?: string): void;
    setReadOnly(readOnly: boolean): void;
    /** Redraws every label after the editor locale changed. */
    relocalize(): void;
}
/**
 * Word-style title bar: quick access toolbar, document name/state and "Tell me". The shared
 * `office-ui-title-bar` draws it from translated state. The editing mode, Comments and Share sit
 * at the right end of the ribbon tab row (ribbon-actions.ts), as in Word 365; the bar's `account`
 * and `collaboration` slots stay free for a host's account and presence.
 */
export declare function createTitleBar(handlers: TitleBarHandlers, preferences: QuickAccessPreferences): TitleBar;
