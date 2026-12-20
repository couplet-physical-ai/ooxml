/**
 * Turns one field change of a chart Format pane into a typed chart edit
 * intent (`ChartEditIntent` of `ooxml-core/chart`), the request every product
 * understands: `applyChartEditIntent` runs it over a `ChartSpace`, other
 * products map it onto their own edit path. Returns `null` for a value that is
 * not usable (an empty or out-of-range number) or a target does not support it.
 * A picture fill names its picture as a `data:` URL; the host stores it on save. Advanced properties use
 * the same strict core operations as the product save adapters.
 *
 * @module chart/format-pane-intent
 */
import type { ChartEditIntent, ChartFormatTarget, ChartGradientFill } from 'ooxml-core/chart';
import type { DrawingColor, DrawingFill } from 'ooxml-core/drawingml';
import type { ChartFormatFieldValue } from './format-pane-types.js';
import type { ChartFormatElementView } from './format-pane-view.js';
/** `#RRGGBB` as a DrawingML colour, with the transparency (0..100) as `alpha`. */
export declare function drawingColorFromHex(hex: string, transparency?: number): DrawingColor | null;
/** A pane gradient (hex stops, percent positions) as a DrawingML gradient fill. */
export declare function drawingGradientFrom(gradient: ChartGradientFill): DrawingFill | null;
/** Office's two-stop gradient from `color` towards white, what picking Gradient fill starts with. */
export declare function defaultPaneGradient(color?: string): ChartGradientFill;
export declare function gradientEdit(current: ChartGradientFill, part: string, value: ChartFormatFieldValue): ChartGradientFill | null;
/** The intent of field `field` set to `value` on `target`, or `null` (see the module notes). */
export declare function chartFormatFieldIntent(view: ChartFormatElementView, target: ChartFormatTarget, field: string, value: ChartFormatFieldValue): ChartEditIntent | null;
