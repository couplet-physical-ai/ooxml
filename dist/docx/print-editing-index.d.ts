import type { Node as DocumentNode } from 'prosemirror-model';
export interface PrintParagraphPosition {
    id: string;
    start: number;
    end: number;
}
/** Index immutable editor documents and immutable page render roots independently. */
export declare class PrintEditingIndex {
    private readonly pages;
    private doc;
    private root;
    private renderVersion;
    private paragraphs;
    private positions;
    private byBlock;
    private byMerge;
    private lines;
    private renderedLines;
    private pageLines;
    private linePositions;
    constructor(pages: HTMLElement);
    update(doc: DocumentNode): void;
    position(id: string, offset: number): number | undefined;
    private firstEndingAtOrAfter;
    between(from: number, to: number): Iterable<PrintParagraphPosition>;
    at(pos: number): PrintParagraphPosition | undefined;
    block(id: string): readonly HTMLElement[];
    has(line: HTMLElement): boolean;
    cellLines(cell: Element): HTMLElement[];
    mergeLines(id: string): readonly HTMLElement[];
    adjacent(line: HTMLElement, direction: number): HTMLElement;
    pageStep(line: HTMLElement, direction: number): HTMLElement;
    nearest(x: number, y: number, cell?: HTMLElement): HTMLElement | undefined;
    clear(): void;
}
