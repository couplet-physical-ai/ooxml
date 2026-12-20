/**
 * `animation-behavior-values` - the value one `p:anim` behaviour contributes
 * at a given progress, following PowerPoint's formula semantics (see
 * `animation-ppt-formula-ground-truth.md`): `#ppt_x`/`#ppt_y` are the shape's
 * authored CENTRE and `#ppt_w`/`#ppt_h` its size, all as slide fractions and
 * all constant for the effect; a `p:tav/@fmla` transforms `$`, the value
 * interpolated between that stop's own `p:val` and the next one's.
 *
 * Without the `#`, `ppt_x`... name the attribute's value when the behaviour
 * STARTS. Boomerang's exit shrinks the width to `ppt_w*.05` over its first
 * half, then ramps `ppt_w` -> `ppt_w/.05`; PowerPoint's video shows the
 * second half growing from that sliver back to full width (14 px wide one
 * second in), not snapping back to `#ppt_w` and on to twenty times it.
 *
 * @module render/animation-behavior-values
 */
import type { PptxAnimBehavior } from 'ooxml-core/pptx';
import type { PptFormulaVars } from './animation-ppt-formula.js';
/** A resolved behaviour value: a number, or a discrete string (`visible`). */
export type BehaviorValue = number | string;
/** Variable prefix a `#ppt_*` (authored) reference is rewritten to. */
export declare const AUTHORED_VAR_PREFIX = "orig_";
/**
 * Evaluate a behaviour formula: `#ppt_x` reads `orig_ppt_x` (the authored
 * geometry), a bare `ppt_x` reads `ppt_x` (the value at the behaviour's start).
 */
export declare function evaluateBehaviorFormula(formula: string, vars: PptFormulaVars): number | undefined;
/** Whether the behaviour's value can be resolved at all (every stop/formula parses). */
export declare function isResolvableAnim(behavior: PptxAnimBehavior, vars: PptFormulaVars): boolean;
/**
 * The value a `p:anim` produces at `progress` (already eased), given the
 * attribute's `underlying` value (what lower-priority behaviours left).
 */
export declare function animValueAt(behavior: PptxAnimBehavior, progress: number, underlying: BehaviorValue | undefined, vars: PptFormulaVars): BehaviorValue | undefined;
//# sourceMappingURL=animation-behavior-values.d.ts.map