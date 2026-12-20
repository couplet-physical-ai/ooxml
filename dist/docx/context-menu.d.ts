import type { EditorView } from 'prosemirror-view';
import { type MenuItem } from './context-menu-items.js';
import { type EditorLocale } from './localization.js';
import type { RibbonAction } from './ribbon-action.js';
import type { NoteKind } from './note-commands.js';
import type { ResolvedWordCustomization } from './customization.js';
/** `items` without the `hidden` ids; a removed group start passes its separator on. */
export declare function withoutMenuItems(items: readonly MenuItem[], hidden: ReadonlySet<string>): MenuItem[];
export interface ContextMenuHost {
    /** Element the menu is appended to (inside the shadow root, so theme tokens apply). */
    container: HTMLElement;
    /** Element whose `contextmenu` events open the menu. */
    target: HTMLElement;
    view(): EditorView | undefined;
    /** Returns focus to the document surface (which may be non-editable). */
    focusDocument(): void;
    readOnly(): boolean;
    /** The footnote or endnote whose text editor is open, if any. */
    activeNote?(): {
        kind: NoteKind;
        id: string;
    } | undefined;
    locale(): EditorLocale;
    run(action: RibbonAction): void;
    warn(message: string): void;
    /** The host customisation: entries capabilities remove and host commands to add. */
    customization(): ResolvedWordCustomization;
}
export interface ContextMenu {
    readonly isOpen: boolean;
    readonly element: HTMLElement | undefined;
    open(x: number, y: number): void;
    /** Opens at the caret, for Shift+F10 and the ContextMenu key. */
    openAtCaret(): void;
    close(restoreFocus?: boolean): void;
}
export declare function createContextMenu(host: ContextMenuHost): ContextMenu;
