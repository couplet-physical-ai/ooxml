/**
 * The Chart Design galleries every product shares: Chart Styles (the curated presets of
 * `ooxml-core/chart` `style-presets`), Change Colors (Colorful Palettes 1-4 and Monochromatic
 * Palettes 1-13, `color-palettes`) and Quick Layout (Layout 1-11, `quick-layouts`). Each builder
 * returns DOM-free section data with English labels and SVG tiles; a product maps it onto its own
 * ribbon gallery (PowerPoint's `RibbonGalleryModule`, Excel's gallery control) and translates the
 * label templates, then applies a pick through its chart edit path (`chart/edit`
 * `applyChartStylePreset`, `applyChartColorPalette`, `applyChartQuickLayout`, or the product's own
 * model mapping of them).
 *
 * @module chart/design-galleries
 */
import { type ChartColorScheme } from 'ooxml-core/chart';
/** One gallery tile. `label` is English; `labelTemplate` + `labelParams` translate it. */
export interface ChartGalleryItem {
    id: string;
    label: string;
    labelTemplate: string;
    labelParams?: Record<string, number>;
    previewSvg: string;
    applied: boolean;
}
export interface ChartGallerySection {
    id: string;
    /** English section title, when the gallery has sections. */
    title?: string;
    columns: number;
    tileWidth: number;
    tileHeight: number;
    items: ChartGalleryItem[];
}
export declare const CHART_STYLE_TILE: {
    readonly width: 60;
    readonly height: 44;
};
export declare const CHART_COLOR_TILE: {
    readonly width: 96;
    readonly height: 14;
};
export declare const CHART_LAYOUT_TILE: {
    readonly width: 56;
    readonly height: 44;
};
/** Chart Styles: one section of the curated presets; `appliedId` marks the current one. */
export declare function chartStyleGallerySection(appliedId?: string): ChartGallerySection;
/** Change Colors: the Colorful and Monochromatic sections resolved under `scheme`. */
export declare function chartColorGallerySections(scheme: ChartColorScheme, appliedId?: number): ChartGallerySection[];
/** Quick Layout: Layout 1-11; `appliedN` marks the layout the chart shows. */
export declare function chartQuickLayoutGallerySection(appliedN?: number): ChartGallerySection;
/** The layout number of a Quick Layout item id (`layout5` is 5), or `undefined`. */
export declare function chartQuickLayoutItemNumber(id: string): number | undefined;
