import type { VisioComment, VisioDocument, VisioPage, VisioShape } from 'ooxml-core/visio';
import type { OfficeCommentThread } from '../controls.js';
/** The conversation of the comments on the page itself; shape conversations are `shape:<id>`. */
export declare const PAGE_THREAD = "page";
export declare const commentThreadId: (comment: Pick<VisioComment, 'shapeId'>) => string;
export declare const threadShapeId: (thread: string) => string | undefined;
export declare function findCommentShape(shapes: readonly VisioShape[], id: string): VisioShape | undefined;
/**
 * The page's comments as shared-pane threads: Visio's comments are flat, so the comments on one
 * shape (or on the page itself) read as one conversation, oldest first in saved order.
 */
export declare function visioCommentThreads(document: VisioDocument, page: VisioPage): OfficeCommentThread[];
/**
 * Speech-bubble count markers at the top right of commented shapes (a nested shape uses its
 * top-level shape) and at the page's top left corner, drawn in screen pixels on the paper SVG.
 */
export declare function drawCommentMarkers(svg: SVGSVGElement, document: VisioDocument, page: VisioPage, zoom: number): void;
