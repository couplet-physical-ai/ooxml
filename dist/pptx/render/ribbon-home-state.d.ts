import type { PptxThemeColorRef } from 'ooxml-core/pptx';
import type { RibbonHomeViewState } from './ribbon-home-spec.js';
export * from './ribbon-home-spec.js';
export * from './ribbon-home-state-objects.js';
export * from './ribbon-home-state-extras.js';
export * from './ribbon-home-menus.js';
export * from './ribbon-home-crop.js';
/** A colour trigger's current value and the data its popover shows. */
export interface HomeColourInput {
    value: string;
    ref?: PptxThemeColorRef;
    /** Deck theme colour map; omit to hide the theme palette. */
    themeColors?: Readonly<Record<string, string>>;
    /** Recently used colours, newest first. */
    recent?: readonly string[];
}
export declare function homeColourState(disabled: boolean, input: HomeColourInput): {
    disabled: boolean;
    value: string;
    colour: {
        themeColors: Readonly<Record<string, string>> | undefined;
        selectedRef: PptxThemeColorRef | undefined;
        recent: readonly string[] | undefined;
    };
};
export interface ClipboardHomeInput {
    editable: boolean;
    hasSelection: boolean;
    hasClipboard: boolean;
    formatPainterActive: boolean;
    /** The selection carries formatting the painter can pick up. */
    canFormatPaint: boolean;
    /** False when the host offers no Format Painter at all. */
    showFormatPainter: boolean;
}
/** Paste/Cut need edit rights; Copy needs only a selection; the painter stays armed to cancel. */
export declare function clipboardHomeControls(input: ClipboardHomeInput): RibbonHomeViewState['controls'];
export interface FontHomeInput {
    /** Text can be edited on the current selection. */
    enabled: boolean;
    bold: boolean;
    italic: boolean;
    underline: boolean;
    strikethrough: boolean;
    shadow: boolean;
    /** Font colour popover; omit when the host offers no colour picker. */
    fontColor?: HomeColourInput;
    /** Highlight popover (no theme palette). */
    highlight?: HomeColourInput;
    /** Current character spacing in 1/100 pt, marked in the menu. */
    characterSpacing?: number;
}
export declare function fontHomeControls(input: FontHomeInput): RibbonHomeViewState['controls'];
export type RibbonHomeAlign = 'left' | 'center' | 'right' | 'justify';
export interface ParagraphHomeInput {
    enabled: boolean;
    /** Omit when the binding cannot read the alignment, so no pressed state is reflected. */
    align?: RibbonHomeAlign;
    /** The selection's list kind: reflected as the Bullets or Numbering toggle being pressed. */
    list?: 'bullet' | 'numbered' | 'none';
    /** Current line spacing multiplier, columns and text direction, marked in their menus. */
    lineSpacing?: number;
    columns?: number;
    textDirection?: string;
}
export declare function paragraphHomeControls(input: ParagraphHomeInput): RibbonHomeViewState['controls'];
/** Model-pixel step of one Decrease/Increase Indent press. */
export declare const RIBBON_HOME_INDENT_STEP = 24;
export type ParagraphHomeAction = {
    kind: 'indent';
    delta: number;
} | {
    kind: 'align';
    align: RibbonHomeAlign;
};
/** What a Paragraph intent asks the host to do; undefined for ids this strip does not own. */
export declare function paragraphHomeAction(id: string): ParagraphHomeAction | undefined;
/** Narrow a stored alignment to the four values the strip can show as pressed. */
export declare function paragraphHomeAlign(value: unknown): RibbonHomeAlign | undefined;
/**
 * Find and Replace open the host's find panel, so they are always available.
 * Pass `findOpen` when the host can tell whether that panel is showing and
 * both buttons reflect it as pressed; omit it to show no pressed state.
 */
export declare function editingHomeControls(input?: {
    findOpen?: boolean;
    selectAll?: boolean;
}): RibbonHomeViewState['controls'];
//# sourceMappingURL=ribbon-home-state.d.ts.map