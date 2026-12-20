import type { DiagramPictureResolver } from './smartart-picture.js';
export type { DiagramPictureResolver } from './smartart-picture.js';
import { type PropertyValues } from 'lit';
import type { DiagramDrawing } from 'ooxml-core/diagram';
import { OfficeElement } from '../base.js';
import { type SchemeColors, type SchemeFonts, type SmartArtRenderReport } from './smartart-svg.js';
export type { SchemeColors, SchemeFonts, SmartArtRenderReport } from './smartart-svg.js';
export { renderDiagramDrawing } from './smartart-svg.js';
export type OfficeSmartArtRenderEvent = CustomEvent<SmartArtRenderReport>;
/**
 * `<office-ui-smartart>` draws the cached drawing of a SmartArt diagram (core
 * `DiagramDrawing`, from `ooxml-core/diagram`) as SVG. Set `drawing` (and
 * optionally `schemeColors`, resolved theme colours such as `{ accent1: '#4472c4' }`,
 * and `schemeFonts`, the theme's `major`/`minor` Latin typefaces);
 * `label` becomes the accessible name (`role="img"`). It never re-lays-out a diagram: it shows
 * what the producing application last computed. Approximations (preset outlines drawn as
 * rectangles, gradient and pattern fills, 3D) are reported honestly in the
 * `office-smartart-render` event detail and in `data-approximated` attributes, never hidden.
 */
export declare class OfficeUiSmartArt extends OfficeElement {
    static styles: import("lit").CSSResult[];
    static properties: {
        drawing: {
            attribute: boolean;
        };
        schemeColors: {
            attribute: boolean;
        };
        schemeFonts: {
            attribute: boolean;
        };
        pictureResolver: {
            attribute: boolean;
        };
        label: {
            type: StringConstructor;
        };
    };
    drawing: DiagramDrawing | undefined;
    schemeColors: SchemeColors;
    schemeFonts: SchemeFonts;
    pictureResolver: DiagramPictureResolver | undefined;
    label: string | null;
    private figure;
    private lastReport;
    constructor();
    /** The report of the last render (undefined while empty). */
    get report(): SmartArtRenderReport | undefined;
    /** The SVG is rebuilt only when the drawing or the scheme colours change. */
    protected willUpdate(changed: PropertyValues<this>): void;
    protected updated(changed: PropertyValues<this>): void;
    protected render(): SVGSVGElement | import("lit").TemplateResult<1>;
}
export declare const defineSmartArt: import("../index.js").Definer;
