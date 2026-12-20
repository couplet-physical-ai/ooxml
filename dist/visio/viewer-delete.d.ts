import type { VisioEdit } from 'ooxml-core/visio';
import type { ViewerState } from './controller.js';
/**
 * The edits that delete the current selection, with the generated graphics and callout leaders
 * that belong to it, and the sentence to announce. Undefined when nothing can be deleted.
 */
export declare function planDeleteSelection(state: ViewerState): {
    edits: VisioEdit[];
    message: string;
} | undefined;
