/**
 * `animation-direction-options` - which directions the Animation pane offers
 * for a preset: only the ones PowerPoint itself has a variant (a
 * `presetSubtype`) for, so a picked direction always saves as a subtype and
 * behaviour tree PowerPoint recognises.
 *
 * Ground truth: every `MsoAnimEffect` was driven through COM with every
 * `MsoAnimDirection` it accepts and the saved subtype read back (core's
 * `animation-behavior-captures.json`). Fly and Crawl accept all eight
 * directions (edges and corners); Wipe, Peek and Stretch accept the four
 * edges; Float In has no direction at all (Float Up / Float Down are
 * separate presets), so it no longer shows a picker that saved nothing.
 *
 * @module render/animation-direction-options
 */
import { type PptxAnimationDirection, type PptxElementAnimation } from 'ooxml-core/pptx';
/** Every direction value, edges first then corners. */
export declare const DIRECTION_VALUES: readonly PptxAnimationDirection[];
/**
 * Direction -> i18n dictionary key, for every picker in every binding, so the
 * bindings spell a direction the same way without each keeping its own map.
 */
export declare const ANIMATION_DIRECTION_LABEL_KEYS: Readonly<Record<PptxAnimationDirection, string>>;
/** Presets that expose the direction picker. */
export declare const DIRECTIONAL_PRESETS: ReadonlySet<string>;
/** The directions `preset` offers, empty when it has none. */
export declare function directionValuesForPreset(preset: string | undefined): readonly PptxAnimationDirection[];
/** Read a native direction by comparing its subtype to the choices the writer emits. */
export declare function directionForAnimationSubtype(preset: string, subtype: number | undefined): PptxAnimationDirection | undefined;
/**
 * The direction a picker shows for an entry: its own, else PowerPoint's
 * default for every directional preset here ("From Bottom", subtype 4;
 * Stretch's default "Across" has no picker value, so its first edge).
 */
export declare function effectiveDirection(entry: Pick<PptxElementAnimation, 'direction'> | undefined, values: readonly PptxAnimationDirection[]): PptxAnimationDirection | undefined;
/**
 * The directions offered for an element's animation entry: its entrance's,
 * else its exit's (the pane edits one `direction` per entry). Empty when the
 * element has no directional preset.
 */
export declare function directionValuesFor(slideAnimations: readonly PptxElementAnimation[], elementId: string): readonly PptxAnimationDirection[];
//# sourceMappingURL=animation-direction-options.d.ts.map