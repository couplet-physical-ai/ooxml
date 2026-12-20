import type { ThemePaletteColumn } from 'ooxml-core/color';
import type { PptxThemeColorRef } from 'ooxml-core/pptx';
import type { OfficeColorPick, OfficeThemeSwatchPosition } from '../../form/color-grid.js';
import { type ThemeColorPickerCommit } from './theme-color-picker-state.js';
import type { ThemeColorSwatchColumn } from './theme-color-swatches.js';
export type { OfficeColorPick, OfficeColorPickEvent, OfficeThemeSwatchPosition, } from '../../form/color-grid.js';
/** What `pptx-ui-color-grid` shows for a deck: its own swatches and the current one. */
export interface ThemeColorGridView {
    palette: ThemePaletteColumn[];
    selectedTheme: OfficeThemeSwatchPosition | null;
}
/**
 * PowerPoint's Theme Colors for the shared grid: the swatches `buildThemeColorSwatchGrid` resolved
 * from the deck (so they match what the slide paints), and the swatch the stored theme reference,
 * or else the colour, selects.
 */
export declare function themeColorGridView(columns: readonly ThemeColorSwatchColumn[], selectedRef: PptxThemeColorRef | undefined, selectedHex: string | undefined): ThemeColorGridView;
type Translate = (key: string, params?: Record<string, string | number>) => string;
/** What a recent-colours row's `pptx-ui-color-grid` shows: Recent Colors and nothing else. */
export interface RecentColorsGridView {
    palette: [];
    standardColors: [];
    recentColors: readonly string[];
    label: string;
    recentHeading: string;
    recentLabel: (hex: string) => string;
}
/**
 * The "Recent Colors" row under an inspector colour picker, as a `pptx-ui-color-grid` with only
 * that section: every binding sets these fields (and `data-testid="pptx-color-recent"`) and
 * hides the row while the list is empty, so the row looks, reads and is named the same
 * everywhere. A pick arrives as `office-color-pick` with source `recent`.
 */
export declare function recentColorsGridView(colors: readonly string[], t: Translate): RecentColorsGridView;
/** The hex and theme reference to store for a pick from that grid; undefined for any other pick. */
export declare function themeColorGridCommit(columns: readonly ThemeColorSwatchColumn[], pick: OfficeColorPick): ThemeColorPickerCommit | undefined;
//# sourceMappingURL=theme-color-grid.d.ts.map