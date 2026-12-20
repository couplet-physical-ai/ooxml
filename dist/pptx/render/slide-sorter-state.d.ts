import type { SlideSorterContextMenuContext } from './slide-sorter-context-menu.js';
import type { SlideSorterKeyActionName } from './slide-sorter-keymap.js';
import type { SlidePasteRequest } from './slide-operations.js';
import type { PptxElement, PptxSlide } from 'ooxml-core/pptx';
export interface SorterSlide {
    id: string;
    hidden?: boolean;
}
export interface SlideSorterState {
    selectedIds: string[];
    anchor: number;
    clipboardIds: string[];
    clipboardSlides?: PptxSlide[];
    clipboardTemplates?: Record<string, PptxElement[]>;
    zoom: number;
}
export declare function createSlideSorterState(slides: readonly SorterSlide[], active: number): SlideSorterState;
export declare function selectSorterSlide(state: SlideSorterState, slides: readonly SorterSlide[], index: number, modifiers?: {
    ctrlKey?: boolean;
    metaKey?: boolean;
    shiftKey?: boolean;
}, context?: boolean): SlideSorterState;
export declare function sorterSelectionIndexes(state: SlideSorterState, slides: readonly SorterSlide[]): number[];
export declare function sorterMenuContext(state: SlideSorterState, slides: readonly SorterSlide[]): SlideSorterContextMenuContext;
export declare function sorterGridColumns(zoom: number): number;
/** A decision descriptor; adapters apply deck operations in descending index order. */
export declare function applySorterAction(state: SlideSorterState, slides: readonly SorterSlide[], action: SlideSorterKeyActionName | 'toggle-hidden', active: number, clipboardSourceSlides?: readonly PptxSlide[], clipboardTemplates?: Record<string, PptxElement[]>): {
    state: SlideSorterState;
    indexes: number[];
    operation?: 'duplicate' | 'delete' | 'toggle-hidden';
    close?: boolean;
    paste?: SlidePasteRequest;
};
/** The destination follows the last selected tile, or the active slide. */
export declare function sorterPasteInsertAt(indexes: readonly number[], active: number, slideCount: number): number;
//# sourceMappingURL=slide-sorter-state.d.ts.map