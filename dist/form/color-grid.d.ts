import { type ThemePaletteColumn, type ThemePaletteSwatch, type ThemePaletteVariant } from 'ooxml-core/color';
import { OfficeElement } from '../base.js';
/** Where a picked colour came from. */
export type OfficeColorSource = 'theme' | 'extra' | 'standard' | 'recent' | 'none' | 'automatic';
/** Detail of `office-color-pick`: `color` is `#rrggbb`, `'none'` or `'automatic'`. */
export interface OfficeColorPick {
    color: string;
    source: OfficeColorSource;
    label: string;
    /** For a Theme Colors swatch: its column (0-9) and, below the base row, its variant. */
    theme?: {
        column: number;
        variant?: ThemePaletteVariant;
    };
    /** For a swatch of the `extraColors` row: its position. */
    index?: number;
}
export type OfficeColorPickEvent = CustomEvent<OfficeColorPick>;
/** A Theme Colors swatch by position: its column and, below the base row, its variant. */
export interface OfficeThemeSwatchPosition {
    column: number;
    variant?: ThemePaletteVariant;
}
/**
 * `<office-ui-color-grid>`: Office's colour picker body. From the top: an optional `automatic-label`
 * command (Automatic) and `none-label` command (No Fill, No Line), "Theme Colors" (ten columns, a
 * base colour over its five lighter and darker variants, built from `themeColors`), "Standard
 * Colors" (preceded by the `extraColors` row when a product has one, such as Visio's variant
 * colours), "Recent Colors" when `recentColors` has any, and an optional `more-label` command (More
 * Colors...). `value` (`#rrggbb`, `'none'` or `'automatic'`) marks the current choice.
 *
 * `themeNames` renames the ten columns and `variantLabel` names their variants (for a translated
 * product). A product that computes its own swatches sets `palette` instead (one column per
 * colour it can resolve, each with up to five variants; a missing one leaves its cell empty), and
 * one that stores theme references marks
 * the current swatch with `selectedTheme`. An empty `palette` leaves out Theme Colors and an empty
 * `standardColors` leaves out Standard Colors, so a product can show Recent Colors on their own.
 * `recentLabel` names the Recent Colors swatches (their hex by default).
 * Choosing emits `office-color-pick`
 * `{ color, source, label, theme?, index? }` (a theme swatch reports its column and variant, so a
 * product can save a theme reference instead of the colour); the More Colors command emits
 * `office-color-more`. Arrow keys move through the swatches and commands, Home and End jump to
 * the ends; ArrowUp on the first row and ArrowDown on the last are left for a host menu. The
 * element is only the grid: a product puts it in its own menu, popup or pane.
 */
export declare class OfficeUiColorGrid extends OfficeElement {
    static styles: import("lit").CSSResult[];
    static properties: {
        themeColors: {
            attribute: boolean;
        };
        themeNames: {
            attribute: boolean;
        };
        palette: {
            attribute: boolean;
        };
        selectedTheme: {
            attribute: boolean;
        };
        variantLabel: {
            attribute: boolean;
        };
        extraColors: {
            attribute: boolean;
        };
        standardColors: {
            attribute: boolean;
        };
        recentColors: {
            attribute: boolean;
        };
        recentLabel: {
            attribute: boolean;
        };
        value: {
            type: StringConstructor;
        };
        label: {
            type: StringConstructor;
        };
        noneLabel: {
            attribute: string;
            type: StringConstructor;
        };
        automaticLabel: {
            attribute: string;
            type: StringConstructor;
        };
        moreLabel: {
            attribute: string;
            type: StringConstructor;
        };
        themeHeading: {
            attribute: string;
            type: StringConstructor;
        };
        standardHeading: {
            attribute: string;
            type: StringConstructor;
        };
        recentHeading: {
            attribute: string;
            type: StringConstructor;
        };
        disabled: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
        };
    };
    /** Ten base colours in Office's order (Background 1, Text 1, Background 2, Text 2, Accent 1-6). */
    themeColors: readonly (string | undefined)[] | null;
    /** Names of the ten columns, when they are not Office's. */
    themeNames: readonly string[] | null;
    /** Names a variant swatch (a translated "Accent 1, Lighter 80%"); English when unset. */
    variantLabel: ((column: string, variant: ThemePaletteVariant) => string) | null;
    /** The Theme Colors grid as the product computes it; replaces `themeColors` and its names. */
    palette: readonly ThemePaletteColumn[] | null;
    /** Marks this Theme Colors swatch, and `value` then marks no swatch. */
    selectedTheme: OfficeThemeSwatchPosition | null;
    /** One more row of theme-bound swatches under the variants. */
    extraColors: readonly ThemePaletteSwatch[];
    standardColors: readonly ThemePaletteSwatch[];
    recentColors: readonly string[];
    /** Names a Recent Colors swatch from its hex (`#RRGGBB`); the hex itself when unset. */
    recentLabel: ((hex: string) => string) | null;
    value: string | null;
    label: string | null;
    noneLabel: string | null;
    automaticLabel: string | null;
    moreLabel: string | null;
    themeHeading: string;
    standardHeading: string;
    recentHeading: string;
    disabled: boolean;
    constructor();
    /** Focus the current choice, or the first item. */
    focus(options?: FocusOptions): void;
    private items;
    private pick;
    private more;
    private onKey;
    protected willUpdate(): void;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineColorGrid: import("../index.js").Definer;
