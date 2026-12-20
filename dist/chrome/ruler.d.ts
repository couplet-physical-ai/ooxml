import { OfficeElement } from '../base.js';
/** Tick subdivisions per unit for a given unit length in CSS pixels, finer as it grows. */
export declare function rulerDivisions(unitPixels: number): number;
/** A draggable marker on the ruler (an indent, a tab stop, a margin handle). */
export interface RulerMarker {
    /** Identifies the marker in events and in its `data-marker` attribute. */
    name: string;
    /** CSS pixels from the ruler's start edge, at 100% zoom. */
    position: number;
    /** Which side of the ruler the pointer sits on; defaults to `bottom`. */
    edge?: 'top' | 'bottom';
    /** Accessible name of the marker. */
    label?: string;
}
/** Detail of `ruler-marker-move`, `ruler-marker-commit` and `ruler-marker-cancel`. */
export interface RulerMarkerEventDetail {
    name: string;
    /** Pointer position in CSS pixels from the start edge at 100% zoom (zoom already removed). */
    position: number;
}
/**
 * `<office-ui-ruler>`: an Office ruler (inches by default). The product positions it
 * and says where zero is: `origin` is the CSS-pixel offset of zero from the ruler's start edge,
 * `scale` the CSS pixels per unit (96 at 100% for inches). `orientation="vertical"` draws a
 * side ruler; `direction="reverse"` makes values grow toward the start edge, as Visio's
 * vertical ruler grows upward from the page bottom. `density` (1 by default) is the share of the
 * subdivisions shown: 0.5 draws every second tick and 0.25 every fourth (Visio's Normal and
 * Coarse ruler subdivisions).
 *
 * Page rulers add: `extent` (the ruler's own length in px, as long as the page), `marginStart` /
 * `marginEnd` (shaded margin bands), `zoom` (the ruler is shown at that CSS zoom) and
 * `labelsWithinMargins` (whole-unit labels only between the margins, counted up from `origin`).
 * `markers` are draggable: the element fires `ruler-marker-move` while one is dragged (the host
 * answers by updating `markers` to preview), then `ruler-marker-commit` on release or
 * `ruler-marker-cancel`; all carry a `RulerMarkerEventDetail`. Without a `label` the ruler is
 * hidden from assistive technology; with one it is an image with that name.
 */
export declare class OfficeUiRuler extends OfficeElement {
    static styles: import("lit").CSSResult[];
    static properties: {
        orientation: {
            type: StringConstructor;
            reflect: boolean;
        };
        origin: {
            type: NumberConstructor;
        };
        scale: {
            type: NumberConstructor;
        };
        direction: {
            type: StringConstructor;
        };
        density: {
            type: NumberConstructor;
        };
        extent: {
            type: NumberConstructor;
        };
        marginStart: {
            type: NumberConstructor;
        };
        marginEnd: {
            type: NumberConstructor;
        };
        zoom: {
            type: NumberConstructor;
        };
        labelsWithinMargins: {
            type: BooleanConstructor;
        };
        label: {
            type: StringConstructor;
        };
        markers: {
            attribute: boolean;
        };
    };
    orientation: string;
    origin: number;
    scale: number;
    direction: string;
    density: number;
    extent: number;
    marginStart: number;
    marginEnd: number;
    zoom: number;
    labelsWithinMargins: boolean;
    label: string;
    markers: readonly RulerMarker[];
    private frame;
    private zoomApplied;
    private observer;
    constructor();
    connectedCallback(): void;
    disconnectedCallback(): void;
    private schedule;
    protected willUpdate(): void;
    protected updated(): void;
    private get zoomFactor();
    private pointerPosition;
    private emit;
    private dragMarker;
    private draw;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineRuler: import("../index.js").Definer;
