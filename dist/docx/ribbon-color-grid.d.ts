import type { ThemeCatalog, ThemeColorReference } from 'ooxml-core/docx';
export interface ColorGridOptions {
    /** Label of the first row's "clear" command, or omitted when the property cannot be cleared. */
    noneLabel?: string;
    /** The document theme the Theme Colors row shows; asked of the editor when omitted. */
    theme?: ThemeCatalog | undefined;
}
/** A picked colour: `#rrggbb` or `'none'`, and for a Theme Colors swatch its theme reference. */
export type ColorGridChoice = (value: string, theme?: ThemeColorReference) => void;
/** Detail of `docx-document-theme`: the editor fills in its document theme. */
export interface DocumentThemeRequest {
    theme?: ThemeCatalog | undefined;
}
/**
 * Word's colour picker on the shared `office-ui-color-grid`: a no-colour row, Theme Colors (the
 * document theme's ten columns, each a colour over the five variants Word derives from it),
 * Standard Colors and More Colors (the browser's colour dialog). A choice is reported as
 * `#rrggbb`, or `'none'`; a Theme Colors swatch also reports the theme reference Word stores for
 * it, so the colour follows a later theme change.
 */
export declare function openColorGridPopover(anchor: HTMLElement, choose: ColorGridChoice, options?: ColorGridOptions): void;
