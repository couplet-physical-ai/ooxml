import { type DocumentModel, type StyleEdit } from 'ooxml-core/docx';
import { type EditorLocale } from './localization.js';
import { selectionStyle } from './style-commands.js';
type StyleDialogOptions = {
    model: DocumentModel;
    selection: ReturnType<typeof selectionStyle>;
    locale: EditorLocale;
    modify: boolean;
    tableOnly?: boolean;
    submit(edit: StyleEdit): boolean;
};
export declare function createStyleDialog(options: StyleDialogOptions): {
    element: HTMLElement;
    open: () => void;
};
export {};
