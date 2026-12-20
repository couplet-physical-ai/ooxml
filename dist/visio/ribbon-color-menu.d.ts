import { type VisioPage, type VisioThemeColorRef } from 'ooxml-core/visio';
import type { OfficeColorPick, OfficeUiColorGrid } from '../controls.js';
import type { VisioFormattingAction } from './ribbon-action.js';
/** What a colour menu paints: a shape's fill, its line, or its text. */
export type ColorTarget = 'fill' | 'line' | 'font' | 'text-outline';
export declare const MORE_COLORS = "More Colors...";
/**
 * Office's colour picker for a ribbon menu or the Format Shape pane: Theme Colors, Standard
 * Colors, recent colours, No Fill or No Line, and More Colors. `data-color-grid` names the target.
 */
export declare function colorGrid(doc: Document, target: ColorTarget): OfficeUiColorGrid;
/**
 * The formatting action a picked colour (`#rrggbb` or `'none'`) stands for. `theme` is the Theme
 * Colors swatch it came from: the colour is then saved as Visio's theme formula.
 */
export declare function colorAction(target: ColorTarget, color: string, theme?: VisioThemeColorRef): VisioFormattingAction;
export declare const THEME_COLUMN_NAMES: readonly string[];
/** The page's Theme Colors as the picker shows them: ten columns and the variant colours row. */
export declare function pageThemeGrid(page: VisioPage | undefined): {
    colors: string[];
    variants: {
        hex: string;
        label: string;
    }[];
};
/** The theme reference a pick from the grid stands for; undefined for a fixed colour. */
export declare function pickedThemeColor(pick: OfficeColorPick): VisioThemeColorRef | undefined;
/** The value all `values` share, or undefined when they differ or there are none. */
export declare function commonColor(values: readonly (string | undefined)[]): string | undefined;
