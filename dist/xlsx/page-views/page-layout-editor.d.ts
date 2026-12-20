import { type PageViewRect } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
export interface PageEditorOptions {
    ctx: EditorContext;
    doc: Document;
    scaled: HTMLElement;
    /** The cell's rectangle in the scaled canvas, or undefined when no page shows it. */
    rectOf(row: number, col: number): PageViewRect | undefined;
    scale(): number;
    done(): void;
}
export interface PageEditor {
    readonly editing: boolean;
    begin(row: number, col: number, text: string): void;
    cancel(): void;
    rectFor(at: {
        row: number;
        col: number;
    }): PageViewRect | undefined;
}
export declare function createPageEditor(o: PageEditorOptions): PageEditor;
