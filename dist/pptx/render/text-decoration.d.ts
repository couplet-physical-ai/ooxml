/**
 * OOXML underline / strikethrough -> CSS text-decoration resolution, shared by
 * every binding's text renderer.
 *
 * Pure, framework-agnostic: returns a neutral record of CSS text-decoration
 * properties (literal-union `textDecorationStyle` plus `px` strings). Each
 * binding casts it into its own style type at the call site.
 */
import type { TextStyle } from 'ooxml-core/pptx';
/** CSS `text-decoration-style` keyword values. */
export type CssTextDecorationStyle = 'solid' | 'double' | 'dotted' | 'dashed' | 'wavy';
/**
 * CSS properties that fully describe the visual appearance of an underline or
 * strikethrough decoration. Returned by {@link resolveUnderlineDecorationStyle}.
 */
export interface UnderlineDecorationCss {
    textDecorationStyle?: CssTextDecorationStyle;
    textDecorationThickness?: string;
    textUnderlineOffset?: string;
}
/**
 * Resolve an OOXML underline / strikethrough style to a set of CSS
 * text-decoration properties that make all 16 underline types visually
 * distinct.
 *
 * CSS `text-decoration-style` only has 5 variants (solid, double, dotted,
 * dashed, wavy), so we use `text-decoration-thickness` to differentiate heavy
 * variants and `text-underline-offset` for additional visual separation where
 * compound patterns (dotDash, dotDotDash, dashLong) share the same CSS base
 * style.
 *
 * @param isDoubleStrike Whether a double-strikethrough is requested (wins over
 *                       the underline style).
 * @param underlineStyle The OOXML underline-style token (e.g. `"sng"`,
 *                       `"wavyHeavy"`), or `undefined` / `"none"`.
 */
export declare function resolveUnderlineDecorationStyle(isDoubleStrike: boolean, underlineStyle?: string): UnderlineDecorationCss | undefined;
/**
 * Resolve a run's own `<a:rPr><a:uLn>` (underline line properties: width,
 * compound type, dash pattern, caps) to the CSS that overrides the plain
 * `a:u`-style decoration {@link resolveUnderlineDecorationStyle} produces.
 *
 * `a:uLn` is a distinct, independent line description from `a:u`'s style
 * token - a run can author both (`u="sng"` for the underline TYPE plus a
 * custom-width dashed `uLn` for its STROKE), and the line's own width/dash
 * take priority over whatever the type token implied, exactly as `a:ln`
 * overrides a shape outline's default weight. Previously only the line's
 * colour (`a:uLn/a:solidFill`, via `underlineColor`) was ever rendered; the
 * width and dash preset parsed into {@link TextStyle.underlineLine} were
 * captured for round-trip but never reached the screen.
 *
 * @param underlineLine The run's parsed `a:uLn`, or `undefined`.
 * @param hasUnderline  Whether the run actually renders an underline at all
 *                       (`a:u` present and not `"none"`); a `uLn` on a run
 *                       with no underline has nothing to decorate.
 * @returns The thickness/style override, or `undefined` when the run has no
 *          underline or its `uLn` authors neither a width nor a known dash.
 */
export declare function resolveUnderlineLineDecoration(underlineLine: TextStyle['underlineLine'] | undefined, hasUnderline: boolean): UnderlineDecorationCss | undefined;
/**
 * Whether a run's underline should be split into per-word pieces with a gap
 * under the spaces. Always `false`: although `u="words"` is specified as
 * words-only, PowerPoint 365 draws it continuously, exactly like `sng`
 * (COM-verified: audit-text slide 12's "words under line" is underlined
 * across both spaces). The per-word plumbing ({@link splitWordsForUnderline})
 * stays for callers that opt in explicitly.
 */
export declare function splitsUnderlineIntoWords(_style: {
    underline?: boolean;
    underlineStyle?: string;
} | undefined): boolean;
/** One word-or-whitespace piece of a run's text, for `u="words"` rendering. */
export interface UnderlineWordPiece {
    text: string;
    /** Whether this piece should carry the underline decoration. */
    underline: boolean;
}
/**
 * Split `text` into alternating word / whitespace pieces so a binding can
 * render `a:rPr/@u="words"` (D2-G3) as true per-word underlines with a gap
 * under the spaces between them, by wrapping each `underline: true` piece in
 * its own `<span>` and leaving whitespace pieces undecorated.
 *
 * Wired into the ordinary per-word metric split via `splitStyledRun`
 * (`text-run-spacing.ts`, which emits the words/gaps as sibling `BuiltRun`s)
 * and, for the two run shapes that must stay ONE piece, into
 * `paragraph-run-build.ts` (`BuiltRun.underlineWordPieces`, a ruby run) and
 * `text-tab-run-build.ts` (`TabbedRunPiece.words`, a tab-separated piece) -
 * both fall back to {@link resolveUnderlineDecorationStyle}'s `'words'` case
 * (a single continuous underline) for a binding that does not render the
 * per-piece field yet.
 *
 * @param text Run text to split. Whitespace here means ASCII/Unicode spaces
 *             and tabs; a run already split into `tabLines` should call this
 *             per tab-stop segment, not on the raw unsplit text.
 */
export declare function splitWordsForUnderline(text: string): UnderlineWordPiece[];
//# sourceMappingURL=text-decoration.d.ts.map