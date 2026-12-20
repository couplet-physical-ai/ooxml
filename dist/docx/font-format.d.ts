import { type Ligatures, type ThemeColorReference } from 'ooxml-core/docx';
import type { EditorState } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
export type UnderlineKind = 'none' | 'single' | 'double' | 'dotted' | 'dash' | 'wave';
export type Script = 'none' | 'superscript' | 'subscript';
/** Formatting edited by the Font dialog, in UI units (points instead of twips). */
export interface FontFormat {
    family: string;
    size: number;
    color: string;
    bold: boolean;
    italic: boolean;
    underline: UnderlineKind;
    /** `null` is Word's "Automatic" (the text colour). */
    underlineColor: string | null;
    strike: boolean;
    doubleStrike: boolean;
    script: Script;
    smallCaps: boolean;
    caps: boolean;
    hidden: boolean;
    /** Expanded (positive) or condensed (negative) character spacing in points. */
    spacing: number;
    scale: number;
    /** Baseline displacement in points; positive raises, negative lowers. */
    position: number;
    /** Minimum point size for kerning; zero means off. */
    kerning: number;
    ligatures: Ligatures;
}
/** Changes the Font dialog applies: format fields, and the theme references of picked colours. */
export type FontFormatChanges = Partial<FontFormat> & {
    /** Theme Colors pick of `color` (`w:color/@w:themeColor`). */
    colorTheme?: ThemeColorReference | undefined;
    /** Theme Colors pick of `underlineColor` (`w:u/@w:themeColor`). */
    underlineColorTheme?: ThemeColorReference | undefined;
};
/** A selection's format, with `null` for a field whose value differs across the selection. */
export type FontFormatState = {
    [K in keyof FontFormat]: FontFormat[K] | null;
};
/** The selection's font format (or the caret's), with `null` where the selection mixes values. */
export declare function readFontFormat(state: EditorState, selection?: import("prosemirror-state").Selection): FontFormatState;
/** Applies the fields present in `changes` to the selection; untouched fields keep their values. */
export declare function applyFontFormat(view: EditorView, changes: FontFormatChanges): void;
/** Whether every piece of the selection shows a character border (true), none does (false), or
 * the selection is mixed (null). */
export declare function characterBorderState(state: EditorState): boolean | null;
/**
 * Word's Home > Character Border: boxes the selection in a single half-point line, or removes the
 * box when the whole selection already has one. A border a style gives is switched off with
 * `w:val="none"`.
 */
export declare function toggleCharacterBorder(view: EditorView): void;
