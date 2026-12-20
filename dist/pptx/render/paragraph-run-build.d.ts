/**
 * `buildParagraphRuns`: turns a paragraph's segments into rendered runs.
 * Split out of `text-paragraphs` to keep each module focused; the bullet
 * marker builder this module used to also hold lives in
 * `paragraph-bullet-marker-style.ts` (re-exported here unchanged), and both
 * are reached through the same barrel, so no binding import changes.
 */
import type { TextSegment } from 'ooxml-core/pptx';
import type { ReflectionWrapperStyle } from './reflection.js';
import type { EastAsianBreakOptions } from './text-east-asian-breaks.js';
import type { FieldSubstitutionContext } from './text-field-substitution.js';
import type { RunFontSpec } from './text-metric-tracking.js';
import type { RunEquation, RunHyperlink } from './text-run-meta.js';
import type { RunRuby } from './text-run-ruby.js';
import type { RunStyle } from './text-run-style.js';
import type { ScriptFontFields, ScriptFontPiece } from './text-script-fonts.js';
import type { TabStopSpec } from './text-tab-layout.js';
import type { TabbedLineRun } from './text-tab-run-build.js';
/** One rendered run, as {@link buildParagraphRuns} emits it. */
export interface BuiltRun {
    text: string;
    style: RunStyle;
    hyperlink?: RunHyperlink;
    equation?: RunEquation;
    ruby?: RunRuby;
    segmentIndex?: number;
    charStart?: number;
    /**
     * Per-script (`a:ea`/`a:cs`/`a:sym`) font-fallback pieces for this run's
     * text, when it authors a distinct east-Asian / complex-script / symbol
     * font the text actually needs. Absent for the common single-font case.
     */
    scriptRuns?: ScriptFontPiece[];
    /**
     * Measured tab-stop layout for this run's text, when it contains `\t` and
     * the paragraph authors explicit tab stops (`a:tabLst`). Present INSTEAD OF
     * the ordinary per-word metric split (see `buildParagraphRuns`). Absent for
     * the common no-tab case.
     */
    tabLines?: TabbedLineRun[];
    /** `a:reflection` mirrored-sibling wrapper (see `resolveRunReflection`). */
    reflection?: ReflectionWrapperStyle;
    /**
     * `a:rPr/@u="words"` word/gap pieces of THIS run's own `text` (see
     * `splitWordsForUnderline`), present only on a `ruby` run whose underline
     * is `words`: the ruby annotation reads over the whole base text, so (unlike
     * the ordinary per-word split, which emits separate sibling `BuiltRun`s) the
     * base text has to stay ONE run and this instead lets a binding wrap each
     * word in its own nested span, keeping the single `<ruby>` element intact.
     * Same shape as `scriptRuns`: a word entry carries the run's decoration
     * subset for its own span, a gap entry has no `style` and renders as bare
     * text. When present the run's own `style` has had its underline STRIPPED
     * (an ancestor's underline is drawn through every inline descendant, so a
     * nested gap could never lose it otherwise); a binding renders these in
     * place of `text`, exactly as it renders `scriptRuns`.
     */
    underlineWordPieces?: ScriptFontPiece[];
    /** The advance-carrying space after a hanging `、`/`。` (`text-east-asian-breaks`). */
    hangingSpace?: true;
}
/** Everything the run builder needs besides the paragraph's own segments. */
export interface ParagraphRunBuildInput {
    /** This paragraph's segments, in authored order. */
    paraSegments: readonly TextSegment[];
    /** Each entry's index in the rendered segment list, parallel to the above. */
    paraIndices: readonly number[];
    /** The core-inserted bullet-marker segment to drop, when there is one. */
    markerSegment: TextSegment | undefined;
    /** The body's `a:normAutofit/@fontScale`. */
    fontScale: number;
    /** What a run that declares no font of its own inherits from the body. */
    blockFont: RunFontSpec;
    /** The body's own `a:ea`/`a:cs`/`a:sym` fields, for a run that authors none. */
    blockScriptStyle: ScriptFontFields | undefined;
    /** Parsed `a:pPr/a:tabLst` entries, when the body authors any. */
    tabStops: TabStopSpec[] | undefined;
    /** This paragraph's own (or the body's, when it authors none) `a:pPr/@defTabSz` in px. */
    defaultTabSize: number | undefined;
    /**
     * This paragraph's own (or the body's) `a:pPr/@fontAlgn`, applied to every run
     * as a `vertical-align` fallback - a run's own baseline shift always wins.
     */
    fontAlignment: string | undefined;
    /** Context for `a:fld` substitution, when the caller supplied one. */
    fieldContext: FieldSubstitutionContext | undefined;
    /** Whether the paragraph is right-to-left (tab stops measure from the right). */
    rtl?: boolean;
    /** `@hangingPunct` / `@eaLnBrk="0"` pieces (see `text-east-asian-breaks`). */
    eastAsianBreaks?: EastAsianBreakOptions;
    /** The paragraph says `latinLnBrk="1"`, which changes how Korean runs wrap. */
    latinLineBreak?: boolean;
}
/**
 * Build one paragraph's runs: field-substituted text, per-run CSS, hyperlink,
 * inline equation, and the per-word metric split.
 */
export declare function buildParagraphRuns(input: ParagraphRunBuildInput): BuiltRun[];
export { buildBulletMarkerStyle } from './paragraph-bullet-marker-style.js';
//# sourceMappingURL=paragraph-run-build.d.ts.map