/**
 * `animation-preset-ground-truth` - raw COM-derived facts about what OOXML
 * `p:cTn`/`p:animEffect` nodes retail PowerPoint actually writes for the
 * entrance/exit preset catalogue, gathered for the W3-A pass that closed the
 * "68 entrance / 68 exit preset IDs, only 54/200 non-path IDs covered" gap.
 *
 * Method: `MainSequence.AddEffect(shape, <MsoAnimEffect>, msoAnimateLevelNone,
 * msoAnimTriggerOnPageClick)` on a blank rectangle, then (per row) toggling
 * `Effect.Exit = True`, `SaveAs` to `.pptx`, and reading the saved
 * `ppt/slides/slide1.xml` for the effect's own `p:cTn/@presetClass` /
 * `@presetID` / `@presetSubtype` and whether it also carries a
 * `p:animEffect/@filter`, `p:animScale`, `p:animRot`, or `p:animMotion` child.
 *
 * CONFIDENCE, READ BEFORE TRUSTING AN ENTRY: ids 1-26 are trustworthy for
 * BOTH the numeric id (`presetId`) AND the reveal filter, because the
 * `MsoAnimEffect` constant requested for each one produced a `presetId`
 * that already matched (and cross-validates) the independently-established
 * authoring reverse lookup (`animation-write-mappings.ts`) and UI catalog
 * (`animation-preset-catalog.ts`). From id 27 up, PowerPoint's classic
 * `AddEffect` automation could not reproduce most of the "extended"
 * (post-2007) gallery effects with their full authored richness: it degraded
 * them to a plain `filter="fade"` reveal with none of `animScale`/`animRot`
 * ever set, and (per a `msoAnimEffectColorReveal`/`msoAnimEffectCredits`
 * mismatch discovered in this same pass) the specific `MsoAnimEffect`
 * constant requested did not reliably land on the catalog's assumed id for
 * that gallery name. Rows for ids 27+ are kept here only as a record of what
 * automation produced (still useful: presetId itself is spec-defined and not
 * automation-dependent), NOT as proof of which gallery effect that id
 * "really" is; `PRESET_ID_TO_EFFECT`'s ids 27+ are matched by NAME against
 * the pre-existing, previously-reviewed authoring/catalog tables instead (see
 * the comments next to those entries in `animation-presets-extended.ts`).
 *
 * @module render/animation-preset-ground-truth
 */
/** One COM-observed OOXML `p:cTn` + child-node signature for a preset id. */
export interface AnimationPresetGroundTruthRow {
    presetClass: 'entr' | 'exit';
    presetId: number;
    /** `p:cTn/@presetSubtype`, when present. */
    presetSubtype?: number;
    /** `p:animEffect/@filter`, when the effect carries one. */
    filter?: string;
    /** Whether the saved XML also carried a `p:animScale` node. */
    hasAnimScale: boolean;
    /** Whether the saved XML also carried a `p:animRot` node. */
    hasAnimRot: boolean;
    /** Whether the saved XML also carried a `p:animMotion` node. */
    hasAnimMotion: boolean;
}
/**
 * COM-confirmed rows for entrance/exit preset ids 1-26: the band where the
 * requested `MsoAnimEffect` constant's resulting `presetId` independently
 * matches the authoring/catalog identity already established across prior
 * COM-verification waves (see the module doc above). Ids above 26 are
 * omitted here: PowerPoint's `AddEffect` automation is not a reliable source
 * for the gallery-name identity of those ids for the reasons documented
 * above, even though the numeric id it wrote is real.
 */
export declare const ANIMATION_PRESET_GROUND_TRUTH: readonly AnimationPresetGroundTruthRow[];
//# sourceMappingURL=animation-preset-ground-truth.d.ts.map