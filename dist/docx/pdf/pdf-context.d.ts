/** What the editor can offer the PDF Options step; kept apart from the lazily loaded PDF writer. */
import type { EditorCore } from '../editor-core.js';
import type { PdfOptionsContext } from './pdf-options-form.js';
/** Print Layout's current page and page count (as its status bar shows them); undefined in Draft. */
export declare function editorPageStatus(core: EditorCore): {
    current: number;
    total: number;
} | undefined;
export declare function editorPdfContext(core: EditorCore): PdfOptionsContext;
