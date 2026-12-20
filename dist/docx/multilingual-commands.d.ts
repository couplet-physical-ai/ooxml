import type { EditorView } from 'prosemirror-view';
export type LanguageField = 'language' | 'eastAsiaLanguage' | 'bidiLanguage';
export type MultilingualAction = {
    type: 'paragraphDirection';
    value: 'inherit' | 'ltr' | 'rtl';
} | {
    type: 'language';
    key: LanguageField;
    value: string;
} | {
    type: 'runRtl';
    value: 'inherit' | 'on' | 'off';
};
export declare function applyMultilingualAction(view: EditorView, action: MultilingualAction): void;
