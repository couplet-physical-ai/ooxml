import type { InkCoordinate } from 'ooxml-core/drawingml';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import type { EditorView } from 'prosemirror-view';
import { type InkTarget } from './draw-targets.js';
export declare class InkLasso {
    #private;
    get size(): number;
    /** Holds the strokes of `candidates` inside `polygon` (client points) and frames them. */
    select(view: EditorView, candidates: InkTarget[], polygon: InkCoordinate[]): void;
    /** The held strokes whose drawings are unchanged; the selection is dropped if the document moved on. */
    targets(view: EditorView): InkTarget[];
    /** Drops a selection the document has moved on from (true when it dropped one). */
    follow(doc: ProseMirrorNode | undefined): boolean;
    /** Drops the selection; true when there was one. */
    clear(): boolean;
}
