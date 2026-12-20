import type { ZoomPptxElement } from 'ooxml-core/pptx';
import type { RibbonGraphicTarget, RibbonZoom } from '../render/ribbon-insert-state.js';
import type { InsertText } from './ribbon-graphic-insert.js';
export declare function pickRibbonZoom(host: HTMLElement, target: RibbonGraphicTarget, kind: RibbonZoom, text: InsertText, current: () => RibbonGraphicTarget | undefined, onInserted?: () => void): Promise<ZoomPptxElement | undefined>;
//# sourceMappingURL=ribbon-zoom-picker.d.ts.map