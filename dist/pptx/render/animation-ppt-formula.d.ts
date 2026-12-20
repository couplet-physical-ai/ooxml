/**
 * Pure evaluator for PowerPoint's `p:anim`/`p:tav` geometry-formula language
 * (ECMA-376 S19.5, seen on `from`/`to`/`by` attributes and `p:tav`/`p:tav@fmla`
 * values that target `ppt_x`/`ppt_y`/`ppt_w`/`ppt_h`).
 *
 * Grammar (a hand-rolled recursive-descent parser, no `eval`/`Function`):
 *
 * ```
 * expr    := term (('+' | '-') term)*
 * term    := power (('*' | '/') power)*
 * power   := unary ('^' power)?        // right-associative
 * unary   := ('-' | '+')? primary
 * primary := number | variable | call | '(' expr ')'
 * call    := name '(' expr (',' expr)* ')'
 * ```
 *
 * Variables: `$` (the sampled time/interpolation parameter), and
 * `ppt_x`/`ppt_y`/`ppt_w`/`ppt_h` (an optional leading `#` is accepted and
 * ignored, matching PowerPoint's own `#ppt_x` spelling), `pi`, `e`.
 * Functions: `abs sqrt sin cos tan atan min max` (`min`/`max` take 2+ args).
 *
 * See `animation-ppt-formula-ground-truth.md` for the real-PowerPoint samples
 * this grammar was derived from.
 *
 * @module render/animation-ppt-formula
 */
export type PptFormulaVars = Readonly<Record<string, number>>;
/**
 * Evaluate a PowerPoint animation geometry formula (`#ppt_x+0.1`,
 * `(#ppt_h/3+#ppt_w*0.1)`, `#ppt_y-sin(pi*$)/3`, ...) against a fixed set of
 * variables. Variable lookups are case-insensitive and a leading `#` on a
 * `ppt_*` token is optional. Returns `undefined` (never throws) on a syntax
 * error, an unknown identifier/function, a wrong function arity, or a
 * non-finite result (e.g. division by zero) so a caller can fall back rather
 * than animate to a garbage position.
 */
export declare function evaluatePptFormula(formula: string, vars?: PptFormulaVars): number | undefined;
/** Canonical (lower-cased) variable names this module understands. */
export declare const PPT_FORMULA_GEOMETRY_VARS: readonly ['ppt_x', 'ppt_y', 'ppt_w', 'ppt_h'];
export type PptFormulaGeometryVar = (typeof PPT_FORMULA_GEOMETRY_VARS)[number];
//# sourceMappingURL=animation-ppt-formula.d.ts.map