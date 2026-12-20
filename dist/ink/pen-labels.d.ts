import type { InkPen } from 'ooxml-core/drawingml';
/** Office's ink colours, offered for a pen. */
export declare const INK_PEN_COLORS: readonly {
    value: string;
    name: string;
}[];
/** The strip's texts, translated by the product. `{kind}`, `{size}` and `{color}` fill a pen name. */
export interface InkPensLabels {
    group: string;
    /** "{kind}: {size} mm, {color}" */
    pen: string;
    kinds: Record<InkPen['kind'], string>;
    thickness: string;
    colors: string;
    remove: string;
    moreColors: string;
    /** Colour names by English name (`Black`, `Red`...). */
    colorNames?: Readonly<Record<string, string>>;
    /** Tooltip line under a pen's name. */
    description: string;
    /** Heading of Office's standard colours under the ink colours. */
    standardColors?: string;
    /** The product's language, for thicknesses (`0,5 mm` in German). */
    locale?: string;
}
export declare const DEFAULT_INK_PENS_LABELS: InkPensLabels;
