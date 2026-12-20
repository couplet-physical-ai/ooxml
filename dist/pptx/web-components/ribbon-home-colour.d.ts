import type { PptxThemeColorRef } from 'ooxml-core/pptx';
import type { RibbonHomeColourModel, RibbonHomeColourSpec, RibbonHomeViewState } from '../render/index.js';
export type HomeColourPick = (hex: string, ref?: PptxThemeColorRef) => void;
/** Paint the colour popover: theme palette, standard swatches, recent colours, custom colour. */
export declare function paintHomeColour(doc: Document, popup: HTMLElement, spec: RibbonHomeColourSpec, model: RibbonHomeColourModel | undefined, value: string | number | undefined, state: RibbonHomeViewState, pick: HomeColourPick): void;
//# sourceMappingURL=ribbon-home-colour.d.ts.map