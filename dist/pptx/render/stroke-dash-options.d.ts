/**
 * `stroke-dash-options` - the pure option catalogue backing every binding's
 * stroke/dash-pattern picker (shape/connector line style, table borders).
 *
 * WHY this lives in shared: the 12 `ST_PresetLineDashVal` values are plain
 * data with no framework in them. They previously sat inside
 * `packages/react/src/viewer/constants/connectors-strokes.ts`, which meant a
 * binding porting the picker had to retype the list (and its i18n keys) by
 * hand. `packages/react` now re-exports {@link STROKE_DASH_OPTIONS} from here
 * so there is exactly one list to update.
 *
 * @module render/stroke-dash-options
 */
import type { StrokeDashType } from 'ooxml-core/pptx';
/** A selectable stroke dash pattern with its English label and i18n key. */
export interface StrokeDashOption {
    value: StrokeDashType;
    label: string;
    i18nKey: string;
}
/**
 * Every `ST_PresetLineDashVal` value offered by the inspector's dash-pattern
 * select, in the same order React's `connectors-strokes.ts` used.
 */
export declare const STROKE_DASH_OPTIONS: readonly StrokeDashOption[];
//# sourceMappingURL=stroke-dash-options.d.ts.map