import { type TemplateResult } from 'lit';
import { OfficeElement } from '../base.js';
/**
 * `action` is set when a tile's context menu entry was chosen instead of the tile itself, or to the
 * `#rrggbb` a footer command that asks for a colour brought (`OfficeGalleryAction.input`).
 */
export type OfficeGalleryPickEvent = CustomEvent<{
    gallery: string;
    itemId: string;
    action?: string;
}>;
/** The tile under the pointer (or keyboard focus) of a gallery whose state sets `preview`. */
export type OfficeGalleryPreviewEvent = CustomEvent<{
    gallery: string;
    itemId: string;
}>;
/** The preview ended: the pointer left the tiles, the popup closed or a pick was made. */
export type OfficeGalleryPreviewEndEvent = CustomEvent<{
    gallery: string;
}>;
/**
 * An entry of a tile's context menu (right-click, the Menu key or Shift+F10), or a command of the
 * popup's footer.
 */
export interface OfficeGalleryAction {
    id: string;
    label: string;
    /**
     * Footer only: the command asks for a colour first. `color` opens the browser's colour dialog
     * (Office's More Colors), starting at `value`; `eyedropper` samples one from the screen with the
     * EyeDropper API and is left out where the browser has none. The pick then carries the chosen
     * `#rrggbb` as its `action`.
     */
    input?: 'color' | 'eyedropper' | undefined;
    /** The colour a `color` input starts at (`#rrggbb`). */
    value?: string | undefined;
}
/** One tile. `preview` is SVG markup, parsed as an SVG document with executable parts removed. */
export interface OfficeGalleryItem {
    id: string;
    /** The accessible name. */
    label: string;
    /** The tooltip, when it differs from the name. */
    title?: string | undefined;
    applied?: boolean | undefined;
    preview?: string | undefined;
    /** Context menu entries; a plain click still picks the tile itself. */
    actions?: readonly OfficeGalleryAction[] | undefined;
}
export interface OfficeGallerySection {
    title?: string | undefined;
    /** One entry per row with its name beside the preview (Office's labelled menus, such as Borders). */
    list?: boolean | undefined;
    columns: number;
    tileWidth: number;
    tileHeight: number;
    items: readonly OfficeGalleryItem[];
}
/** A gallery, translated. With `command` it is a single button that picks the first item. */
export interface OfficeGalleryState {
    id: string;
    label: string;
    /** Trigger name in the inline strip; defaults to "More <label>". */
    moreLabel?: string | undefined;
    disabled?: boolean | undefined;
    disabledReason?: string | undefined;
    command?: {
        icon: string;
        large?: boolean | undefined;
        hint?: string | undefined;
        /** A toggle command (View Gridlines): reflected as `aria-pressed`. */
        pressed?: boolean | undefined;
    } | undefined;
    sections: readonly OfficeGallerySection[];
    /** Tiles shown inline (`mode="inline"`); defaults to the first section's items. */
    inline?: readonly OfficeGalleryItem[] | undefined;
    /**
     * Emit `previewEvent` while a tile is hovered or keyboard-focused and `previewEndEvent` when
     * that stops (Themes, Colors, ...: the host shows the result without committing it).
     */
    preview?: boolean | undefined;
    /** Commands listed under the tiles of the popup ("Format Background..."); a click picks `id`. */
    footer?: readonly OfficeGalleryAction[] | undefined;
}
/**
 * `<office-ui-gallery>`: Office's ribbon gallery (Shape Styles, Themes, Table Styles). Set
 * `state` (`OfficeGalleryState`, translated). `mode="inline"` shows a strip of tiles beside a
 * More button; otherwise the trigger is a labelled dropdown (`chevron-only` keeps just the
 * chevron, `icon` names its glyph). The popup opens below the trigger, keeps inside the window
 * and closes on Escape, an outside press or a pick. `mode="panel"` shows labelled sections directly
 * for modal pickers, with arrow/Home/End selection and no dropdown trigger; `compact` shows its
 * tiles without visible labels, sharing the panel's width around previews at their size, and lets
 * arrow keys only move focus, for a pane whose pick applies at once. ArrowDown on the trigger
 * opens it and focuses the first tile. Dropdown arrows/Home/End move focus across sections
 * without applying a choice.
 * A pick emits `office-gallery-pick` `{ gallery, itemId }`.
 *
 * Tiles render in the light DOM beside the host's children (Lit renders the template into the
 * host itself) so products can query them (`data-gallery-item`); the rules join the host's root
 * once. Static `pickEvent`, `triggerAttribute`, `popupAttribute`, `itemAttribute` and
 * `compactAttribute` keep a product's published names; override `triggerIcon()` to draw a product
 * glyph.
 */
export declare class OfficeUiGallery extends OfficeElement {
    static pickEvent: string;
    static previewEvent: string;
    static previewEndEvent: string;
    /** Hover time before the first preview shows, so sweeping across the strip does not flash. */
    static previewDelayMs: number;
    /** Grace before a preview ends, so moving between tiles does not flash the original. */
    static previewEndDelayMs: number;
    static triggerAttribute: string;
    static popupAttribute: string;
    static itemAttribute: string;
    static compactAttribute: string | null;
    static styles: import("lit").CSSResult[];
    /** `mode`, `chevron-only`, `icon` and `compact` are read from the attributes. */
    static get observedAttributes(): string[];
    private model;
    private locked;
    private opened;
    private previewing;
    private previewStartTimer;
    private previewEndTimer;
    private menu;
    attributeChangedCallback(name: string, old: string | null, value: string | null): void;
    get state(): OfficeGalleryState | undefined;
    set state(value: OfficeGalleryState | null | undefined);
    private stateJson;
    /** The parsed preview of each tile, kept while its markup is unchanged so Lit leaves it alone. */
    private parsed;
    private parsedPreview;
    /** Forget previews of tiles the new state no longer has. */
    private pruneParsed;
    get disabled(): boolean;
    set disabled(value: unknown);
    get open(): boolean;
    set open(value: unknown);
    close(): void;
    /** Close the popup and menu but leave a running preview for the pick that follows to settle. */
    private dismiss;
    private canPreview;
    private startPreview;
    private endPreview;
    private findItem;
    private openMenu;
    private closeMenu;
    private readonly onMenuOutside;
    private onTileContextMenu;
    private onMenuKey;
    private menuTemplate;
    get trigger(): HTMLButtonElement;
    /** The open popup; while closed it is not in the DOM, so this is a detached hidden placeholder. */
    get popup(): HTMLElement;
    private readonly closedPopup;
    /** The trigger glyph: `command.icon` for a command, else the `icon` attribute. */
    triggerIcon(): Element | null;
    private iconNode;
    private emptyIcon;
    private readonly stripFit;
    connectedCallback(): void;
    /** Host attributes (never written before the element is connected). */
    private markHost;
    disconnectedCallback(): void;
    private unavailable;
    private pick;
    private onTrigger;
    private onKey;
    /** The Menu key and Shift+F10 open a tile's context menu where the tile is. */
    private onTileKey;
    private readonly onOutside;
    private readonly onEscape;
    private readonly position;
    private cleanup;
    private tile;
    private lightTemplate;
    /** Footer commands; one that asks for a colour first (see {@link OfficeGalleryAction.input}) does that. */
    private footer;
    private onFooter;
    /** A footer command's colour arrived: pick it with the colour as its `action`. */
    private pickColor;
    private readonly onColorInput;
    private section;
    /** The tiles are light-DOM children of the host, shown through this slot. */
    protected render(): TemplateResult<1>;
    protected updated(): void;
}
export declare const defineGallery: import("../index.js").Definer;
export { parseSvgPreview } from './safe-svg.js';
