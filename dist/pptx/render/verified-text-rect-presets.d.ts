/**
 * The allowlist of preset names whose geometry text rectangle
 * (`evaluatePresetShape(...).textRect`) is COM-verified against real
 * PowerPoint, consumed by `text-body-rect.ts`.
 *
 * Split out of that module to keep it under the repo's 300-LOC file-size
 * convention; see `resolveTextBodyRectPadding` there for how this set gates
 * rendering.
 *
 * @module render/verified-text-rect-presets
 */
/**
 * Preset names whose `rect` in core's geometry table is VERIFIED against
 * PowerPoint, lower-cased.
 *
 * Nothing had ever read `PresetShapeGeometryDefinition.rect`, so nothing had
 * ever checked it. Measuring PowerPoint directly (a deck of one shape per
 * preset, opened through COM, with `TextFrame.TextRange.Bound*` read off
 * single-glyph and wrapped-text probes at zero body insets on a 200x100pt box)
 * originally put 65 of 194 preset rects within 0.02 of PowerPoint and found
 * **117 that disagree**, several catastrophically: `pentagon` evaluated to a
 * NEGATIVE bottom edge, `heart` and `moon` collapsed to zero (both referenced
 * a `3wd4`/`3hd4` guide that does not exist: the built-in `wd`/`hd` family is
 * division-only, `wd2..wd12`/`hd2..hd12`, with no multiples), `flowChartDecision`
 * and `diamond` returned a quarter-size box (mirroring bug: `r`/`b` reused the
 * CENTER guide instead of the far-edge mirror of `l`/`t`), and the whole
 * ellipse and rounded-rect families reported the full bounding box where
 * PowerPoint insets by 0.1464 and 0.0244 respectively. A follow-up pass
 * (2026-09, gap G1) re-derived and re-measured `ellipse`, `roundRect`,
 * `diamond`, `pentagon`, `heart`, `moon`, `plus`, the whole `round*Rect`/
 * `snip*Rect` family, `flowChartDecision`, `triangle`, `rtTriangle`, `hexagon`
 * and the `math*` symbols (all now on this list). `mathMultiply`,
 * `parallelogram` and `trapezoid` resisted re-derivation from path guides;
 * wave 2 transcribed the spec's own `<a:rect>` formulas for every preset
 * (core `preset-text-rect-*.ts`, consulted ahead of the old table), and those
 * three match their COM measurements within ~0.1px, so they are listed too.
 * A wave-2 follow-up then COM-measured every remaining ECMA-transcribed
 * preset in that table (all 93 entries total): all but one (`sun`, see below)
 * matched within tolerance and are listed here, so the table now has no
 * unverified entries left.
 *
 * So the rectangle is honoured only for the presets on this list. That is not
 * timidity: consuming an unverified preset would move text on common shapes to
 * measurably WRONG places, which is worse than the (also wrong) full box they
 * use otherwise. The remaining entries belong to whoever owns
 * `ooxml-core/src/pptx/core/geometry`; as each is corrected against the same
 * measurement it can simply be added here.
 *
 * Lower-cased raw preset names, deliberately NOT `getShapeType`: that
 * normaliser folds whole families together (`can` -> `cylinder`,
 * `oval` -> `ellipse`), and this is a per-PRESET fact, keyed the way core's own
 * `lookupPresetShape` keys it.
 *
 * `pie`'s entry in `preset-text-rect-table.ts` is a corrected reading of a
 * genuinely broken ECMA source (the spec's own `<rect>` has `t`/`r` swapped,
 * see that file's comment), fixed BY ANALOGY to `noSmoking`/`smileyFace`/
 * `teardrop` (the same idx/idy/il/ir/it/ib guide set); this wave's COM
 * measurement confirms the corrected reading matches PowerPoint exactly, so
 * `pie` is listed below with the rest.
 *
 * `sun` IS now listed (2026-09-06). At the time this comment was first written
 * it deliberately kept a pre-existing hand-derived `rect`
 * (`preset-shape-definitions-misc.ts`, `discL`/`discT`/`discR`/`discB`, the
 * central disc's own extents), and a COM measurement showed that rect was
 * wrong: at 200x100pt and the default `adj`, PowerPoint measures
 * l=64.65,t=32.32,r=135.27,b=67.68, while the disc rect evaluated to
 * l=50,t=25,r=150,b=75 (7.3% off, well outside the 0.02 tolerance every other
 * entry here meets), and the closest re-derivation tried then (the diagonal
 * ray's inner band edge) still missed by ~1.5% on every edge. A later
 * geometry fix (`preset-shape-definitions-misc.ts`, commit `1da163776`)
 * replaced the rect with the disc's OWN inscribed axis-aligned rectangle
 * (touching the disc ellipse at 45deg, the same construction `ellipse`'s own
 * text rect uses against its full bounding ellipse): `trl`/`trt`/`trr`/`trb`,
 * built from `cos`/`sin` guides against the disc radius. Re-measured via COM
 * (PowerPoint 2016) against that same target (l=64.65,t=32.32,r=135.27,
 * b=67.68 at 200x100pt) and a second aspect ratio (l=51.72,t=38.79,
 * r=108.22,b=81.21 at 160x120pt), the new formula matches both within 0.1%,
 * so `sun` now belongs on this list too (see
 * `preset-text-rect.test.ts`'s `sun` case for the regression guard). This
 * closes the module's last remaining gap: every preset this project carries a
 * geometry-table `rect` for is now COM-verified.
 */
export declare const VERIFIED_TEXT_RECT_PRESETS: ReadonlySet<string>;
//# sourceMappingURL=verified-text-rect-presets.d.ts.map