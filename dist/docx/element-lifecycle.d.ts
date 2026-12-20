import { DocxEditorApi } from './element-api.js';
import { type DocumentView } from './document-views.js';
import type { DocxEditorMode } from './events.js';
/**
 * The lifecycle surface of `<docx-editor>` that every framework handle exposes: pages, zoom,
 * history, the editing mode and the document view. Each member reads the live editor, so the
 * values are current whenever they are called; the matching events (`page-change`,
 * `zoom-change`, `mode-change`, `dirty-change`) say when to read them again.
 */
export declare abstract class DocxEditorLifecycle extends DocxEditorApi {
    /** The page shown in Print Layout (from 1); 1 in the views without pages. */
    getPage(): number;
    /** The number of pages Print Layout shows (approximate pagination); 1 without pages. */
    getPageCount(): number;
    /** Scrolls Print Layout to `page` (from 1, clamped to the pages); false in a view without pages. */
    goToPage(page: number): boolean;
    /** The next page in Print Layout; false on the last page or without pages. */
    nextPage(): boolean;
    /** The previous page in Print Layout; false on the first page or without pages. */
    previousPage(): boolean;
    /** The zoom in percent (100 is actual size). */
    getZoom(): number;
    /**
     * Zooms to `percent`, clamped to the status bar's range (25 to 200), as a zoom the
     * reader chose: the automatic fit to a narrow window stops. False for a value that is not a number.
     */
    setZoom(percent: number): boolean;
    /** One zoom step (10 percentage points) in. */
    zoomIn(): boolean;
    /** One zoom step (10 percentage points) out. */
    zoomOut(): boolean;
    /** Whether Undo would change the story being edited (false while read-only or loading). */
    canUndo(): boolean;
    /** Whether Redo would change the story being edited (false while read-only or loading). */
    canRedo(): boolean;
    /** Undoes the last edit, as Ctrl+Z does; false when nothing could be undone. */
    undo(): boolean;
    /** Redoes the last undone edit, as Ctrl+Y does; false when nothing could be redone. */
    redo(): boolean;
    /** `view` while the editor is read-only for any reason (the host's switch, a role, a lock), else `edit`. */
    getMode(): DocxEditorMode;
    /**
     * Sets the host's read-only switch, as the Editing / Viewing button does, and reports
     * `readonly-change`. `edit` cannot lift a `viewer` role or another lock: `getMode()` then stays
     * `view`.
     */
    setMode(mode: DocxEditorMode): void;
    /** The document view shown: `print` (Print Layout), `draft`, `web`, `read`, `outline` or `focus`. */
    getView(): DocumentView;
    /** Switches the document view, as View > Views does; false for an unknown view. */
    setView(view: DocumentView): boolean;
}
