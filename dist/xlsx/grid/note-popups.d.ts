import { type CellAddress, type Comment, type Worksheet } from 'ooxml-core/xlsx';
import { type EditorContext } from 'ooxml-core/xlsx/ui';
import type { GridView } from './grid-view.js';
export declare const isNote: (comment: Comment) => boolean;
/** Whether every note of the sheet is shown: saved with the workbook, or pinned for viewing. */
export declare function allNotesShown(ctx: EditorContext): boolean;
/** Show All Notes: shows or hides every note of the sheet (saved, undoable), or pins them in a view that cannot edit. */
export declare function toggleAllNotes(ctx: EditorContext): void;
/** Whether the note at `at` is shown by Show/Hide Note (saved with the workbook, or pinned for viewing). */
export declare function notePinned(ctx: EditorContext, sheet: Worksheet, at: CellAddress): boolean;
/** Show/Hide Note: shows the note at `at` or hides it again, saved and undoable where the workbook can be edited. */
export declare function toggleNotePinned(ctx: EditorContext, sheet: Worksheet, at: CellAddress): void;
export declare function showNavigatedNote(ctx: EditorContext, sheet: Worksheet, at: CellAddress): void;
export declare function renderAnnotation(popup: HTMLElement, comment: Comment): void;
export declare function placeAnnotationPopup(popup: HTMLElement, box: {
    x: number;
    y: number;
    w: number;
}, width: number, height: number): void;
export declare function installNotePopups(view: GridView): () => void;
