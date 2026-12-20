import { OfficeElement } from '../base.js';
/** A category of the list on the left. `description` is shown under the chosen layout. */
export interface OfficeSmartArtCategory {
    id: string;
    label: string;
    description?: string | undefined;
}
/** One layout of the gallery. `family` picks the default tile drawing (list, process, ...). */
export interface OfficeSmartArtLayout {
    id: string;
    category: string;
    label: string;
    family?: string | undefined;
    /** The node texts the items editor starts from when the layout is chosen. */
    defaultItems?: readonly string[] | undefined;
}
/** What the picker edits: the chosen layout and, with the items editor, the node texts. */
export interface OfficeSmartArtValue {
    layout: string;
    items: string[];
}
/**
 * Draws a layout's preview: SVG markup (parsed with executable parts removed) or an element the
 * host built (a live render), or null for the default family tile. `tile` is true for a gallery
 * tile, false for the large preview beside it; `size` is the box in pixels.
 */
export type OfficeSmartArtPreview = (layout: OfficeSmartArtLayout, size: {
    width: number;
    height: number;
}, tile: boolean) => string | Element | null | undefined;
export interface OfficeSmartArtPickerLabels {
    categories: string;
    layouts: string;
    items: string;
}
/**
 * `<office-ui-smartart-picker>`: the body of every product's Insert SmartArt dialog: a category
 * list, a gallery of layout tiles (`role="listbox"`), and a pane with the chosen layout's large
 * preview, name and its category's description. The product owns the dialog around it, the OK and
 * Cancel buttons and the diagram model. The host sets `categories`, `layouts` and `labels`
 * (translated), and optionally `drawPreview` (a live render; without it each tile draws its
 * layout family in `accent`). `items-editor` adds a text box of node texts, one per line, seeded
 * from the chosen layout's `defaultItems`. Read and write the choice with `value` and the shown
 * category with `category`; choosing a category selects its first layout.
 *
 * Emits `office-smartart-change` with the value on every choice or edit, and
 * `office-smartart-activate` with the value when a tile is double-clicked or Enter is pressed on
 * it (the host inserts, as OK would).
 */
export declare class OfficeUiSmartArtPicker extends OfficeElement {
    static styles: import("lit").CSSResult[];
    static properties: {
        itemsEditor: {
            type: BooleanConstructor;
            attribute: string;
        };
        accent: {
            type: StringConstructor;
        };
    };
    /** Shows the node texts editor. */
    itemsEditor: boolean;
    /** The fill of the default tiles (a CSS hex or rgb colour). */
    accent: string | null;
    private categoryList;
    private layoutList;
    private text;
    private draw;
    private shown;
    private choice;
    private readonly previews;
    constructor();
    get categories(): readonly OfficeSmartArtCategory[];
    set categories(value: readonly OfficeSmartArtCategory[]);
    get layouts(): readonly OfficeSmartArtLayout[];
    set layouts(value: readonly OfficeSmartArtLayout[]);
    get labels(): OfficeSmartArtPickerLabels;
    set labels(value: Partial<OfficeSmartArtPickerLabels>);
    get drawPreview(): OfficeSmartArtPreview | undefined;
    set drawPreview(value: OfficeSmartArtPreview | undefined);
    /** The category whose layouts the gallery shows. */
    get category(): string;
    set category(value: string);
    /** The choice; `items` leaves out blank lines and surrounding spaces. */
    get value(): OfficeSmartArtValue;
    set value(value: OfficeSmartArtValue);
    /** Shows `id`'s layouts and selects the first, unless the choice is already one of them. */
    private showCategory;
    private pick;
    private chooseCategory;
    private visible;
    private onTileKey;
    private preview;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineSmartArtPicker: import("../index.js").Definer;
