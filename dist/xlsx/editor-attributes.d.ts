import { type EditorThemeMode } from './theme/index.js';
/**
 * Attribute <-> property mapping for `<xlsx-editor>`. Properties are the source of truth: an
 * attribute change goes through the property setter only when it would change the value, and a
 * property change is written back only when the attribute would differ, so the two directions
 * cannot ping-pong (the docx editor's scheme).
 */
export declare const XLSX_EDITOR_ATTRIBUTES: readonly ['locale', 'read-only', 'file-name', 'author-name', 'theme', 'show-toolbar', 'show-formula-bar'];
export type XlsxEditorAttribute = (typeof XLSX_EDITOR_ATTRIBUTES)[number];
export declare const DEFAULT_FILE_NAME = "Book1.xlsx";
export declare const DEFAULT_AUTHOR_NAME = "Author";
/** The element properties the attributes drive. */
export interface AttributeProperties {
    locale: string;
    readOnly: boolean;
    fileName: string;
    authorName: string;
    theme: EditorThemeMode;
    showToolbar: boolean;
    showFormulaBar: boolean;
}
export declare function isXlsxEditorAttribute(name: string): name is XlsxEditorAttribute;
/** attributeChangedCallback body: attribute -> property. */
export declare function applyAttribute(target: AttributeProperties, name: XlsxEditorAttribute, value: string | null): void;
/** Property setter tail: property -> attribute. A no-op where the element has no DOM (SSR). */
export declare function reflectAttribute(element: Element, name: XlsxEditorAttribute, value: string | boolean): void;
