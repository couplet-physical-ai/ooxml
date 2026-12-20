import { type EditorState } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import type { ThemeColorReference } from 'ooxml-core/docx';
export type BorderPreset = 'horizontal' | 'none' | 'bottom' | 'top' | 'left' | 'right' | 'all' | 'outside' | 'insideH' | 'insideV';
/**
 * Sets the shading fill of the selected paragraphs to `#rrggbb`, or with `null` removes it. A
 * Theme Colors pick keeps its theme reference (`w:themeFill`), so the fill follows the theme.
 */
export declare function setShading(view: EditorView, value: string | null, theme?: ThemeColorReference): boolean;
/**
 * Borders > Horizontal Line: a new empty paragraph with a bottom border after the current one,
 * followed by an empty paragraph for the caret. It is saved as an ordinary paragraph border.
 */
export declare function insertHorizontalLine(view: EditorView): boolean;
/**
 * Word's Borders menu. A side preset toggles: when every selected paragraph already has all of its
 * sides the borders are removed, otherwise they are added. `none` removes every border.
 */
export declare function setBorders(view: EditorView, preset: BorderPreset): boolean;
export interface BordersAndShading {
    /** Sides to draw; the other sides lose their border. */
    sides: Partial<Record<'top' | 'bottom' | 'left' | 'right', boolean>>;
    style: 'single' | 'double' | 'dotted' | 'dashed';
    sizeEighthPoints: number;
    /** `#rrggbb`, or `null` for automatic. */
    color: string | null;
    /** `#rrggbb`, or `null` for no shading. */
    fill: string | null;
    /** The Theme Colors reference of `color` (`w:themeColor`), when it has one. */
    colorTheme?: ThemeColorReference | undefined;
    /** The Theme Colors reference of `fill` (`w:themeFill`); omitted keeps an unchanged fill's. */
    fillTheme?: ThemeColorReference | undefined;
}
/** What the Borders and Shading dialog shows: the first selected paragraph's pen, sides and fill. */
export declare function readBordersAndShading(state: EditorState): BordersAndShading;
/** Borders and Shading dialog: one pen for the chosen sides plus a fill, on every selected paragraph. */
export declare function applyBordersAndShading(view: EditorView, settings: BordersAndShading): boolean;
