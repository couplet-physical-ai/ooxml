/**
 * `slide-transition-options` - the pure option catalogues backing every
 * binding's slide-transition inspector section.
 *
 * WHY this lives in shared: the transition type list, the set of types that
 * pick an orientation instead of a direction, and the arrow glyph/grid tables
 * used by the direction picker are all plain data with no framework in them.
 * They previously sat inside `packages/react`, which meant a binding porting
 * the section had to retype 24 transition values and 12 arrow glyphs by hand,
 * and any new OOXML transition type silently reached one binding only. React
 * now re-exports these from here so there is exactly one list to update.
 *
 * NOTE: each option keeps both a plain-ASCII `label` (English fallback for
 * non-i18n consumers) and an `i18nKey` resolvable through each binding's
 * translator, matching the `{ value, i18nKey }` convention used elsewhere.
 *
 * @module render/slide-transition-options
 */
import type { PptxMorphOption, PptxSlideTransition, PptxTransitionSpeed, PptxTransitionType } from 'ooxml-core/pptx';
/** A selectable slide-transition type with its English label and i18n key. */
export interface SlideTransitionOptionEntry {
    value: NonNullable<PptxSlideTransition['type']>;
    label: string;
    i18nKey: string;
}
/** A selectable value with its English label and i18n key (speed, morph option, ...). */
export interface SlideTransitionValueOption<T extends string> {
    value: T;
    label: string;
    i18nKey: string;
}
/** Every transition type offered by the inspector's Type select. */
export declare const SLIDE_TRANSITION_OPTIONS: readonly SlideTransitionOptionEntry[];
/**
 * Every transition speed (`p:transition/@spd`) offered by the inspector's
 * Speed select, shown for every transition type (including `none`, matching
 * how PowerPoint itself always keeps the Timing > Duration/Speed control live).
 * Defaults to `fast` when the attribute is absent, matching the schema default.
 */
export declare const TRANSITION_SPEED_OPTIONS: readonly SlideTransitionValueOption<PptxTransitionSpeed>[];
/**
 * Morph granularity options (`<p159:morph @option>`), offered only when the
 * selected transition type is `morph`. Defaults to `byObject`, matching
 * PowerPoint's own default when the attribute is absent.
 */
export declare const TRANSITION_MORPH_OPTIONS: readonly SlideTransitionValueOption<PptxMorphOption>[];
/**
 * Transition types whose OOXML attribute is `dir="horz|vert"` (an orientation)
 * rather than one of the cardinal/diagonal direction tokens, so the inspector
 * must show a two-button orientation toggle instead of the arrow grid.
 *
 * `doors` and `window` are COM-verified: PowerPoint's own `PpEntryEffect`
 * enumeration saves `<p14:doors dir="vert"/>` / bare (horz default), and
 * likewise for `p14:window`, exactly like `blinds`/`checker`.
 */
export declare const TRANSITION_ORIENTATION_TYPES: ReadonlySet<PptxTransitionType>;
/** Arrow glyph shown on a direction button, keyed by OOXML direction token. */
export declare const TRANSITION_DIR_ARROWS: Readonly<Record<string, string>>;
/** `[row, column]` slot of each direction token in the 3x3 arrow grid. */
export declare const TRANSITION_DIR_GRID_POSITIONS: Readonly<Record<string, readonly [number, number]>>;
/**
 * Lay the supplied direction tokens out on the 3x3 grid used by the picker.
 *
 * Returned as rows of `token | null` so a view layer can render empty cells as
 * spacers without re-deriving the geometry. Tokens with no grid slot (`in`,
 * `out`, `horz`, `vert`) are omitted; callers fall back to the inline button
 * row for those, which is why the picker only uses the grid above 3 entries.
 */
export declare function buildDirectionGrid(directions: readonly string[]): (string | null)[][];
//# sourceMappingURL=slide-transition-options.d.ts.map