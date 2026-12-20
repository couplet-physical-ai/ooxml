import type { PptxElement, PptxSlide } from 'ooxml-core/pptx';
import type { ViewerMode } from '../types.js';
/** A shallow property patch for a top-level element on an ordinary slide. */
export interface ElementUpdate {
    slideId: string;
    elementId: string;
    patch: Partial<PptxElement>;
}
export interface ElementUpdateOptions {
    /** Optional description for the undo entry. */
    label?: string;
}
export interface ElementUpdateTarget {
    canEdit: boolean;
    mode: ViewerMode;
    loaded: boolean;
    editTemplateMode: boolean;
}
/** Check the editing context before any pending text or document state is touched. */
export declare function assertElementUpdateTarget(target: ElementUpdateTarget): void;
/** Detach caller-owned patches before a binding waits for its render to settle. */
export declare function cloneElementUpdates(updates: readonly ElementUpdate[]): ElementUpdate[];
/**
 * Prepare the entire batch without mutating the document. Duplicate targets
 * apply in input order. Return null for an empty batch or no net change.
 * Nested properties follow updateElement's shallow replacement semantics.
 */
export declare function prepareElementUpdateBatch(slides: readonly PptxSlide[], updates: readonly ElementUpdate[]): PptxSlide[] | null;
export interface ElementUpdateHost {
    getTarget(): ElementUpdateTarget;
    hasActivePointerInteraction(): boolean;
    getSlides(): readonly PptxSlide[];
    commitPendingText(): void;
    commitSlides(slides: PptxSlide[], label?: string): void;
}
/** Synchronous commit adapter for bindings with explicit pre-edit history. */
export declare function commitElementUpdateBatch(updates: readonly ElementUpdate[], options: ElementUpdateOptions | undefined, host: ElementUpdateHost): void;
//# sourceMappingURL=element-update-batch.d.ts.map