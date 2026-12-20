/** Pure context-menu model: which items appear, and which are disabled, for a given editor state. */
import type { EditorView } from 'prosemirror-view';
import type { DrawingWrap } from 'ooxml-core/docx';
import { type NoteKind } from './note-commands.js';
import type { LocalizationKey } from './localization.js';
import type { RibbonAction } from './ribbon-action.js';
import { type TableCommand } from './table-commands.js';
export type MenuCommand = {
    kind: 'clipboard';
    op: 'cut' | 'copy' | 'paste';
} | {
    kind: 'removeLink';
} | {
    kind: 'toggleFieldCodes';
} | {
    kind: 'ribbon';
    action: RibbonAction;
};
export interface MenuItem {
    id: string;
    label: LocalizationKey;
    command: MenuCommand;
    disabled: boolean;
    /** Reason shown when the command is disabled. */
    reason?: LocalizationKey;
    /** Starts a new group; rendered as a separator. */
    separatorBefore: boolean;
    /** A heading shown before this row (Wrap Text over its choices). */
    heading?: LocalizationKey;
    /** A choice in this state (the picture's current wrapping). */
    checked?: boolean;
}
export interface MenuState {
    readOnly: boolean;
    hasSelection: boolean;
    onLink: boolean;
    inTable: boolean;
    /** The selection holds a field, or the caret is in one: Update Field and Toggle Field Codes. */
    onField?: boolean;
    /** An editable chart is selected: Edit Data and Format Chart Area appear. */
    onChart?: boolean;
    /** The Wrap Text choice of the selected picture; set only while a picture is selected. */
    pictureWrap?: DrawingWrap;
    vmlFloat?: true;
    /** The caret touches a note reference or is in a note's text: Convert to Endnote/Footnote. */
    onNote?: {
        kind: NoteKind;
        id: string;
    } | undefined;
    /** The browser exposes an async clipboard read API. */
    canReadClipboard: boolean;
    canTable(command: TableCommand): boolean;
}
/** Items for the current state; table items only exist while the selection is in a table. */
export declare function computeMenuItems(state: MenuState): MenuItem[];
/**
 * The menu state of `view`. `activeNote` is the note whose own text `view` edits: Word offers
 * Convert to Endnote/Footnote there as well as beside the note's reference.
 */
export declare function menuStateFromView(view: EditorView, readOnly: boolean, activeNote?: {
    kind: NoteKind;
    id: string;
}): MenuState;
