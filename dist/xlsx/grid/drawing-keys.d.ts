import type { EditorContext } from 'ooxml-core/xlsx/ui';
import type { DrawingLayer } from './drawings.js';
/**
 * Keys while a picture or chart is selected: Delete removes it, Escape returns to the cells,
 * arrows nudge it. Returns true when the key was handled.
 */
export declare function drawingKeyDown(ctx: EditorContext, layer: DrawingLayer, event: KeyboardEvent): boolean;
