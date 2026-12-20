import type { VisioDocument, VisioShape } from 'ooxml-core/visio';
import type { ViewerState } from './controller.js';
/**
 * A Shape Data date (serial days from 1899-12-30, as Visio caches it) as the reader's short date,
 * with the time when it has one, as Visio's Shape Data window shows it.
 */
export declare function shapeDataDate(value: unknown, locale?: string): string | undefined;
export declare function selectedShape(document: VisioDocument | null, selection: ViewerState['selectedShape'], pageIndex: number): VisioShape | undefined;
export declare function safeExternalHref(value: string): string | undefined;
export declare function shapeDetails(shape: VisioShape): DocumentFragment;
