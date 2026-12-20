import type { InkCoordinate } from 'ooxml-core/drawingml';
import type { EditorView } from 'prosemirror-view';
import type { InkEraseDetail } from '../ink/ink-canvas.js';
import { type InkTarget } from './draw-targets.js';
export interface EraserHost {
    view(): EditorView | undefined;
    active(): boolean;
    client(detail: {
        x: number;
        y: number;
    }): InkCoordinate;
    targets(test: (rect: DOMRect) => boolean): InkTarget[];
}
export declare class InkEraser {
    #private;
    constructor(host: EraserHost);
    push(detail: InkEraseDetail): void;
    cancel(): void;
}
