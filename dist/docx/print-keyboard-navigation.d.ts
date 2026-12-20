import type { EditorView } from 'prosemirror-view';
import type { PrintEditingIndex } from './print-editing-index.js';
import { type CaretAffinity } from './print-caret-affinity.js';
interface Options {
    active(): boolean;
    getView(): EditorView | undefined;
    index: PrintEditingIndex;
    position(id: string, offset: number): number | undefined;
    select(id: string, offset: number, extend?: boolean, affinity?: CaretAffinity): boolean;
    resolveHit(target: Element, x: number): {
        blockId: string;
        offset: number;
    } | null;
    scrollContainer: HTMLElement;
    /** Affinity of the current caret. */
    affinity(): CaretAffinity;
}
export declare function printKeyboardNavigation(options: Options): (event: KeyboardEvent) => void;
export {};
