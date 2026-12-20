import { type EditorThemeMode } from 'ooxml-core/docx/ui';
import type { ReviewDisplayMode } from 'ooxml-core/docx';
/**
 * Attribute <-> property mapping for `<docx-editor>`. Properties stay the source of truth: an
 * attribute change is applied through the property setter only when it would change the value, and
 * a property change is written back to its attribute only when the attribute would differ. That
 * makes each direction idempotent, so the two cannot ping-pong.
 */
export declare const DOCX_EDITOR_ATTRIBUTES: readonly ['locale', 'read-only', 'file-name', 'review-author', 'review-display', 'theme', 'show-thumbnails', 'show-toolbar'];
export type DocxEditorAttribute = (typeof DOCX_EDITOR_ATTRIBUTES)[number];
export declare const DEFAULT_FILE_NAME = "Document1.docx";
export declare const DEFAULT_REVIEW_AUTHOR = "Author";
export declare function normalizeReviewDisplay(value: unknown): ReviewDisplayMode;
/**
 * The last-modified stamp a save records: the host's `reviewAuthor` becomes `cp:lastModifiedBy`.
 * The default name is a placeholder, not a person, so it never overwrites the package's own value.
 */
export declare function modifiedStamp(reviewAuthor: string): {
    author?: string;
};
/** The element properties the attributes drive. */
export interface AttributeProperties {
    locale: string;
    readOnly: boolean;
    fileName: string;
    reviewAuthor: string;
    reviewDisplay: ReviewDisplayMode;
    theme: EditorThemeMode;
    showThumbnails: boolean;
    showToolbar: boolean;
}
export declare function isDocxEditorAttribute(name: string): name is DocxEditorAttribute;
/** attributeChangedCallback body: attribute -> property. */
export declare function applyAttribute(target: AttributeProperties, name: DocxEditorAttribute, value: string | null): void;
/** Property setter tail: property -> attribute. No-op where the element has no DOM (SSR). */
export declare function reflectAttribute(element: Element, name: DocxEditorAttribute, value: string | boolean): void;
