import type { PptxElement } from 'ooxml-core/pptx';
import type { CanvasSize } from '../types.js';
import type { InsertText } from './ribbon-graphic-insert.js';
export declare function pickScreenshot(host: HTMLElement, canvasSize: CanvasSize, clip: boolean, text: InsertText): Promise<PptxElement | undefined>;
export declare function pickScreenRecording(host: HTMLElement, canvasSize: CanvasSize, text: InsertText): Promise<PptxElement | undefined>;
//# sourceMappingURL=ribbon-capture.d.ts.map