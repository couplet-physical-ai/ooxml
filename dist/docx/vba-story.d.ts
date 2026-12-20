import type { Node as ProseMirrorNode } from 'prosemirror-model';
interface Span {
    start: number;
    end: number;
}
interface BodyTable extends Span {
    rows?: (Span & {
        columnSpan: number;
        rowSpan?: number;
        continuation?: boolean;
    })[][];
}
export declare function bodyStory(doc: ProseMirrorNode, formatAcrossCells?: boolean): {
    text: string;
    paragraphs: {
        start: number;
        end: number;
        pos: number;
        editableOffsets: boolean;
    }[];
    positions: (start: number, end: number) => {
        from: number;
        to: number;
    };
    formatPositions: (start: number, end: number) => {
        from: number;
        to: number;
    };
    span: (from: number, to: number) => {
        start: number;
        end: number;
    } | undefined;
    bookmarks: () => {
        name: string;
        start: number;
        end: number;
    }[];
    tables: () => BodyTable[];
    visibleEnd: (end: number) => number;
};
export {};
