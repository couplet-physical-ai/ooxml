/**
 * The intended change behind a formatting patch. A patch holds finished values, so on its own it
 * cannot say what the user changed; a builder records that here, and whoever applies the patch can
 * make the same change on another element ({@link planFormatFanOut}) or over the text being typed
 * right now (`liveTextFormatPatch`).
 *
 * @module render/inspector/format-change
 */
import type { PptxThemeColorRef, ShapeStyle, TextStyle } from 'ooxml-core/pptx';
/** The intended change of a formatting edit. */
export interface FormatChange {
    /** Shape-style fields as the control set them (a key present with `undefined` clears it). */
    readonly shapeStyle?: Partial<ShapeStyle>;
    /** An outline colour pick, evaluated per element (a shape with no line gets one). */
    readonly stroke?: {
        readonly color: string;
        readonly ref?: PptxThemeColorRef | undefined;
    };
    /** Text-style fields: run properties reach every run, body properties the body. */
    readonly textStyle?: Partial<TextStyle>;
    /** Top-level fields every element has (`x`, `y`, `width`, `height`, `rotation`, flips, `opacity`). */
    readonly geometry?: Record<string, unknown>;
    /** Picture fields: `cropLeft`/`Top`/`Right`/`Bottom` and `cropShape`. */
    readonly crop?: Record<string, unknown>;
    /** Picture effects to merge; `null` removes them all (Reset Picture). */
    readonly imageEffects?: Record<string, unknown> | null;
    readonly shapeAdjustments?: Record<string, number> | undefined;
    readonly shapeType?: string;
}
/** The change `patch` was described with, if any. */
export declare function formatChangeOf(patch: object): FormatChange | undefined;
/** Remember `change` as what `patch` does. */
export declare function describeFormatPatch<P extends object>(patch: P, change: FormatChange): P;
/** `next`, a rebuilt copy of the patch `from`, still described by the same change. */
export declare function keepFormatChange<P extends object>(from: object, next: P): P;
//# sourceMappingURL=format-change.d.ts.map