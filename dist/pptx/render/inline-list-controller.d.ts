import type { InlineListSelectionResult } from './inline-list-selection.js';
import type { InlineListReadResult, InlineListSeed } from './inline-list-types.js';
export interface InlineListControllerOptions {
    onRead?: (result: InlineListReadResult) => void;
    /** Observe successful explicit formatting before its caller writes the model. */
    onFormat?: (snapshot: import('./inline-list-types.js').InlineTextEditSnapshot) => void;
    /** Includes descriptor identity, not just the selected element ID. */
    isCurrent?: () => boolean;
}
export interface InlineListController {
    read(): InlineListReadResult;
    format(snapshot: import('./inline-list-types.js').InlineTextEditSnapshot): InlineListReadResult;
    readSelection(selection?: Selection | null): InlineListSelectionResult;
    refresh(): InlineListReadResult;
    dispose(): void;
}
/** Outcome of {@link handleInlineEditorTab}. */
export type InlineEditorTabOutcome = 'indent' | 'tab' | 'suppress';
/**
 * Handle Tab / Shift+Tab inside any binding's inline text editor.
 *
 * When an active inline list session owns the editor/selection and the caret is
 * at the start of a bulleted/numbered paragraph (or a multi-paragraph selection
 * covers bulleted paragraphs for Tab; anywhere in a bulleted paragraph for
 * Shift+Tab), demote or promote the paragraph list level (`0..8`) and return
 * `'indent'`. Otherwise Tab inserts a `\t` character (`'tab'`) and Shift+Tab
 * keeps the caret in the text box (`'suppress'`).
 */
export declare function handleInlineEditorTab(editor: HTMLElement | null | undefined, shiftKey: boolean): InlineEditorTabOutcome;
/** Whether the text of element `id` is being typed in an open list editor. */
export declare function isInlineListOpenFor(id: string): boolean;
/** Undefined means the selection is not owned by a mounted list session. */
export declare function getActiveInlineListSelection(selection?: Selection | null): InlineListSelectionResult | undefined;
/** Selection-scoped convenience; toolbar adapters can retain their own controller instead. */
export declare function applyActiveInlineListFormatting(snapshot: import('./inline-list-types.js').InlineTextEditSnapshot, selection?: Selection | null): InlineListReadResult | undefined;
/** Attach after initial descriptor bindings. Does not seed or rewrite editable children. */
export declare function attachInlineListController(root: HTMLElement, seed: InlineListSeed, options?: InlineListControllerOptions): InlineListController;
//# sourceMappingURL=inline-list-controller.d.ts.map