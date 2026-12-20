import type { DrawingWrap } from 'ooxml-core/docx';
export declare function isDrawingWrap(value: string): value is DrawingWrap;
export declare function defaultDrawingWrap(doc: Document, kind: 'picture' | 'shape'): DrawingWrap | undefined;
export declare function saveDrawingWrap(doc: Document, kind: 'picture' | 'shape', wrap: DrawingWrap): void;
