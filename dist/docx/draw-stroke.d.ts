import type { InkCoordinate, InkPen } from 'ooxml-core/drawingml';
import type { EditorView } from 'prosemirror-view';
import type { InkStrokeDetail } from '../ink/ink-canvas.js';
export interface StrokeHost {
    view(): EditorView | undefined;
    pages(): HTMLElement | undefined;
    pen(): InkPen;
    client(detail: {
        x: number;
        y: number;
    }): InkCoordinate;
    /** A new drawing's name, in the editor's language. */
    name(): string;
}
export declare class InkStrokes {
    #private;
    constructor(host: StrokeHost);
    forget(): void;
    /** Adds a stroke; false when it cannot go on the page (no paragraph to anchor it). */
    add(detail: InkStrokeDetail): boolean;
}
