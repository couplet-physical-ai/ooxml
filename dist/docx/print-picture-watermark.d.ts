import { type PictureWatermarkSpec } from 'ooxml-core/docx';
import type { LayoutPageBox } from 'ooxml-core/docx/layout';
/** Washout as a CSS filter: core's linear map, min(1, 0.3x + 0.8), white stays white. */
export declare const WASHOUT_FILTER: string;
/** The page box a watermark is drawn on; without margins a picture centres on the page. */
export type WatermarkPage = Pick<LayoutPageBox, 'widthPx' | 'heightPx'> & Partial<Pick<LayoutPageBox, 'marginLeftPx' | 'marginRightPx' | 'marginTopPx' | 'marginBottomPx'>>;
/** A header's picture watermark, centred on the page's margins behind the text. */
export declare function pictureWatermarkElement(spec: PictureWatermarkSpec, page: WatermarkPage, url: string | undefined): HTMLElement;
