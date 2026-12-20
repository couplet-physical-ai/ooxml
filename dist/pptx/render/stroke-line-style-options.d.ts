/**
 * `stroke-line-style-options` - the pure option catalogues backing the
 * inspector's compound-line, line-join, and line-cap pickers.
 *
 * WHY this lives in shared: `COMPOUND_LINE_OPTIONS`, `LINE_JOIN_OPTIONS`, and
 * `LINE_CAP_OPTIONS` previously sat inside React's
 * `fill-stroke-options.ts` as bare data with no framework in them, so a
 * binding porting the fill/stroke panel had to retype the 11 values (and
 * their i18n keys) by hand. React now re-exports these from here so there is
 * exactly one list to update.
 *
 * @module render/stroke-line-style-options
 */
import type { ShapeStyle } from 'ooxml-core/pptx';
/** A selectable stroke-styling value with its English label and i18n key. */
export interface StrokeLineStyleOption<T extends string> {
    value: T;
    label: string;
    i18nKey: string;
}
/** Every `a:ln/@cmpd` (compound line) value offered by the inspector. */
export declare const COMPOUND_LINE_OPTIONS: readonly StrokeLineStyleOption<NonNullable<ShapeStyle['compoundLine']>>[];
/** Every `a:ln/a:*Join` (line join) value offered by the inspector. */
export declare const LINE_JOIN_OPTIONS: readonly StrokeLineStyleOption<NonNullable<ShapeStyle['lineJoin']>>[];
/** Every `a:ln/@cap` (line cap) value offered by the inspector. */
export declare const LINE_CAP_OPTIONS: readonly StrokeLineStyleOption<NonNullable<ShapeStyle['lineCap']>>[];
//# sourceMappingURL=stroke-line-style-options.d.ts.map