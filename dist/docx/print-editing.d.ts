import { type CaretAffinity } from './print-caret-affinity.js';
import type { EditorView } from 'prosemirror-view';
import type { ShadedRange } from './field-shading.js';
export interface PrintEditingBridge {
    setActive(active: boolean): void;
    refresh(): void;
    destroy(): void;
    select(blockId: string, offset: number, extend?: boolean, affinity?: CaretAffinity): boolean;
    /** Place the caret on the line nearest a viewport point (the gutter beside the pages). */
    selectNearest(clientX: number, clientY: number): boolean;
    /** Scrolls the range `from..to` into view and highlights it a moment; false when no page shows it. */
    reveal(from: number, to: number): boolean;
}
/** Keep native ProseMirror input, composition, clipboard and history behind the page projection. */
export declare function createPrintEditingBridge(pages: HTMLElement, paper: HTMLElement, getView: () => EditorView | undefined, resolveHit: (target: Element, clientX: number) => {
    blockId: string;
    offset: number;
} | null, scrollContainer?: HTMLElement, ensureBlock?: (id: string, offset: number) => void, 
/**
 * Ranges to shade on the pages for as long as they are returned (editable content controls,
 * fields, a host's decorations), each box with the range's class and CSS part, in order.
 */
shadedRanges?: () => readonly ShadedRange[]): PrintEditingBridge;
