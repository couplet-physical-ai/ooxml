import type { EditorCore } from './editor-core.js';
import type { RibbonAction } from './ribbon.js';
export type WordAlignment = 'left' | 'center' | 'right' | 'justify';
/** The list kinds a control can apply; `remove` takes a paragraph out of its list. */
export type WordListChoice = 'bullet' | 'number';
/** The list the selection is in: a kind a control can apply, `other` for custom lists, or none. */
export type WordListState = WordListChoice | 'other' | null;
/** Whether Undo and Redo would change the story being edited (the shared history when sharing). */
export declare function wordHistoryState(core: EditorCore): {
    canUndo: boolean;
    canRedo: boolean;
};
/** Runs one ribbon action as the building-block controls do; false when nothing may change. */
export declare function runWordAction(core: EditorCore, action: RibbonAction): boolean;
/** A snapshot of the current editor selection, with commands bound to the same editor. */
export declare function wordToolbarProps(core: EditorCore): {
    hostWorkflows: {
        hyperlink: boolean;
        findReplace: boolean;
        picture: boolean;
    };
    canInsertLink: boolean;
    canFindReplace: boolean;
    canInsertPicture: boolean;
    openHyperlinkDialog: () => boolean;
    openFindReplace: () => boolean;
    openImagePicker: () => boolean;
    canReadAloud: boolean;
    readingAloud: boolean;
    readAloudIssue: import("./read-aloud.js").ReadAloudIssue | null;
    onReadAloud: () => import("./read-aloud.js").ReadAloudStart;
    onStopReadAloud: () => boolean;
    labels: {
        [k: string]: string;
    };
    canEdit: boolean;
    list: WordListState;
    selection: {
        from: number;
        to: number;
    } | null;
    bold: boolean | null;
    italic: boolean | null;
    underline: boolean | null;
    fontFamily: string | null;
    fontSize: number | null;
    alignment: WordAlignment | null;
    canUndo: boolean;
    canRedo: boolean;
    onBold: () => boolean;
    onItalic: () => boolean;
    onUnderline: () => boolean;
    onFontFamilyChange: (family: string) => boolean;
    onFontSizeChange: (size: number) => boolean;
    onAlignmentChange: (alignment: WordAlignment) => boolean;
    onListChange: (kind: WordListChoice | 'remove') => boolean;
    onUndo: () => boolean;
    onRedo: () => boolean;
};
export type WordToolbarProps = ReturnType<typeof wordToolbarProps>;
