/**
 * The compound controls of the inspector's Fill section, written once: what
 * each binding draws besides the generic fields (`shape-fill-fields.ts`), and
 * the typed actions its events become.
 *
 * {@link resolveShapeFillView} says which blocks the current fill kind shows
 * (the solid colour picker, the gradient stop list, the pattern swatches and
 * colours, the picture source) and with which values; {@link shapeFillPatch}
 * turns a {@link ShapeFillAction} into the `Partial<ShapeStyle>` the binding
 * commits through its usual shape-style route. A binding keeps only its native
 * template: its colour picker with theme grid and recent colours, a stop row,
 * a swatch button.
 *
 * @module render/inspector/shape-fill-actions
 */
import type { PptxThemeColorRef, ShapeStyle } from 'ooxml-core/pptx';
import type { ShapeFillMode, ShapeFillTarget } from './shape-fill-fields.js';
/** One stop row of the gradient stop list. */
export interface ShapeFillStopView {
    index: number;
    /** `#rrggbb` for the stop's colour input. */
    color: string;
    /** Its theme colour, for the theme grid's highlight. */
    colorRef?: PptxThemeColorRef;
    /** 0-100, rounded. */
    position: number;
    /** Stop opacity, 0-100, rounded. */
    opacity: number;
    /** Stop brightness, -100-100 (the colour's `lumMod`/`lumOff`). */
    brightness: number;
    /** False while only two stops are left (a gradient needs two). */
    removable: boolean;
}
/** One swatch of the pattern grid. */
export interface ShapeFillPatternSwatch {
    value: string;
    labelKey: string;
    selected: boolean;
    /** CSS `background-image` of the swatch tile in the shape's colours, or `undefined`. */
    backgroundImage?: string;
}
/** What a binding draws for the Fill section besides the generic fields. */
export interface ShapeFillView {
    mode: ShapeFillMode;
    /** The solid colour picker (solid fill only). */
    color?: {
        value: string;
        colorRef?: PptxThemeColorRef;
    };
    /** The gradient stop list (gradient fill only). */
    stops?: ShapeFillStopView[];
    /** The pattern swatches and its two colours (pattern fill only). */
    pattern?: {
        swatches: ShapeFillPatternSwatch[];
        foreground: string;
        foregroundRef?: PptxThemeColorRef;
        background: string;
    };
    /** The picture source (picture fill only); `url` is empty when none is set. */
    image?: {
        url: string;
    };
}
/** What a Fill section control did. */
export type ShapeFillAction = {
    type: 'mode';
    mode: ShapeFillMode;
} | {
    type: 'color';
    hex: string;
    ref?: PptxThemeColorRef;
} | {
    type: 'patternPreset';
    preset: string;
} | {
    type: 'patternForeground';
    hex: string;
    ref?: PptxThemeColorRef;
} | {
    type: 'patternBackground';
    hex: string;
} | {
    type: 'addStop';
} | {
    type: 'removeStop';
    index: number;
} | {
    type: 'stopColor';
    index: number;
    hex: string;
    ref?: PptxThemeColorRef;
} | {
    type: 'stopPosition';
    index: number;
    position: number;
} | {
    type: 'stopOpacity';
    index: number;
    opacity: number;
} | {
    type: 'stopBrightness';
    index: number;
    brightness: number;
} | {
    type: 'imageUrl';
    url: string;
};
/** The compound controls the current fill kind of `style` shows. */
export declare function resolveShapeFillView(style: ShapeFillTarget): ShapeFillView;
/** What a Fill action may need besides the style. */
export interface ShapeFillActionContext {
    /** The deck's resolved theme colours: a theme stop's brightness resolves through them. */
    themeColorMap?: Readonly<Record<string, string>> | undefined;
}
/**
 * The style change `action` makes on `style`, or `undefined` when it changes
 * nothing (an unknown stop, removing one of the last two, a non-numeric box).
 */
export declare function shapeFillPatch(style: ShapeFillTarget, action: ShapeFillAction, context?: ShapeFillActionContext): Partial<ShapeStyle> | undefined;
//# sourceMappingURL=shape-fill-actions.d.ts.map