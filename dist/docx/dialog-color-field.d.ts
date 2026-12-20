import type { ThemeColorReference } from 'ooxml-core/docx';
/** A dialog colour: the colour input and, beside it, Word's colour menu with the Theme Colors. */
export interface DialogColorField {
    /** The labelled field: the label, the colour input and the menu button. */
    readonly element: HTMLLabelElement;
    readonly input: HTMLInputElement;
    /** Opens the shared colour menu (Theme Colors, Standard Colors, More Colors). */
    readonly menu: HTMLButtonElement;
    /** The theme reference of the shown colour; cleared when the colour is changed another way. */
    theme: ThemeColorReference | undefined;
    disabled: boolean;
    /** Shows `hex` and its theme reference without reporting a change. */
    set(hex: string, theme?: ThemeColorReference): void;
}
/**
 * A labelled colour field for the Font, Borders and Shading and Page Borders dialogs. The input
 * keeps its label (and the browser's colour dialog); the menu button opens the same colour menu as
 * the ribbon, whose Theme Colors show the document theme. A Theme Colors pick sets the input,
 * reports `input` and `change` like a typed colour, and keeps the reference Word stores
 * (`w:themeColor` with its tint or shade), so the colour follows a later theme change.
 */
export declare function dialogColorField(label: string): DialogColorField;
