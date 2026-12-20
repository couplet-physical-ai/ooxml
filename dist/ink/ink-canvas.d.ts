import { OfficeElement } from '../base.js';
/** The Draw tool the canvas captures for; anything else lets the pointer through. */
export type InkCanvasTool = '' | 'pen' | 'pencil' | 'highlighter' | 'eraser' | 'lasso';
/** One pointer sample, in CSS pixels of the canvas at 100% zoom. */
export interface InkCanvasSample {
    x: number;
    y: number;
    /** 0..1, as the pointer reports it (a mouse reports a constant). */
    pressure: number;
    /** Milliseconds since the stroke began. */
    time: number;
}
/** `office-ink-stroke`: a pen, pencil or highlighter stroke the user finished. */
export interface InkStrokeDetail {
    tool: 'pen' | 'pencil' | 'highlighter';
    samples: InkCanvasSample[];
}
/** `office-ink-erase`: the eraser touched this point (fired on press and every move). */
export interface InkEraseDetail {
    x: number;
    y: number;
    radius: number;
    /** True on the last event of one erasing gesture. */
    done: boolean;
}
/** `office-ink-lasso`: the closed outline the lasso drew. */
export interface InkLassoDetail {
    points: {
        x: number;
        y: number;
    }[];
}
/** The eraser's reach, in CSS pixels at 100% zoom. */
export declare const INK_ERASER_RADIUS = 6;
/**
 * `<office-ui-ink-canvas>`: the Draw tab's pointer surface. The product lays it over the surface it
 * draws on (a page, a sheet) and sets `tool`, the pen's `color` and `width`, and the surface's
 * `zoom`. While a tool is on it captures the pointer and draws the stroke being made, then fires
 * `office-ink-stroke`, `office-ink-erase` or `office-ink-lasso` with coordinates at 100% zoom; the
 * product turns them into document ink. With no tool (the default) it is hidden and lets the
 * pointer through. Touch scrolls unless `touch` (Draw with Touch) is set; a pen or mouse always
 * draws. Escape abandons the gesture in progress (`office-ink-cancel`).
 *
 * `ruler` lays the ruler stencil over the surface, with or without a tool: it is dragged, rotated
 * with the mouse wheel or Shift and the arrow keys (arrows alone move it), and a pen stroke begun
 * near its edge follows the edge in a straight line. `locale` names it in the product's language.
 */
export declare class OfficeUiInkCanvas extends OfficeElement {
    #private;
    static styles: import("lit").CSSResult[];
    static properties: {
        tool: {
            type: StringConstructor;
            reflect: boolean;
        };
        color: {
            type: StringConstructor;
        };
        width: {
            type: NumberConstructor;
        };
        zoom: {
            type: NumberConstructor;
        };
        touch: {
            type: BooleanConstructor;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
            reflect: boolean;
        };
        label: {
            type: StringConstructor;
        };
        ruler: {
            type: BooleanConstructor;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
            reflect: boolean;
        };
        locale: {
            type: StringConstructor;
        };
    };
    tool: InkCanvasTool;
    color: string;
    width: number;
    zoom: number;
    touch: boolean;
    label: string;
    ruler: boolean;
    locale: string;
    constructor();
    /** The ruler's angle in degrees (-180..180), as the user turned it. */
    get rulerAngle(): number;
    connectedCallback(): void;
    disconnectedCallback(): void;
    protected updated(): void;
    protected willUpdate(): void;
    /** Abandons the gesture in progress. */
    cancel(): void;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineInkCanvas: import("../index.js").Definer;
