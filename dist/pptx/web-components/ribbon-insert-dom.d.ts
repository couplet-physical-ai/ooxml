/** Trusted shared artwork only; paths are never taken from host input. */
export declare function insertSvg(doc: Document, path: string, viewBox?: string): SVGSVGElement;
export declare function insertIcon(doc: Document, name: string): SVGSVGElement;
export interface InsertMenuItem {
    id: string;
    label: string;
    /** Optional glyph path, 24px grid unless {@link viewBox} says otherwise. */
    glyph?: string;
    viewBox?: string;
    /** CSS transform applied to the glyph (rotated or skewed shape presets). */
    transform?: string;
    /** Listed but not actionable: the editor has no such feature. */
    disabled?: boolean;
    /** Tooltip; the label by default. */
    title?: string;
    /** A heading drawn above the first entry of each section. */
    section?: string;
    /** Marks the entry that stands for the current choice (the active layout). */
    current?: boolean;
}
export interface InsertMenuOptions {
    /** Office "large" command: a 32px glyph over the label, chevron below. */
    large?: boolean;
    /** Lay the entries out as an icon gallery instead of a list. */
    grid?: boolean;
    /** Office split button: the face runs `primary`, the chevron below opens the menu. */
    split?: {
        primary: () => void;
    };
    /** Content drawn above the entries (the Table grid). */
    header?: HTMLElement;
}
export interface InsertMenuView {
    label: string;
    /** Tooltip of the face (the title and description). */
    title: string;
    /** Name of the chevron of a split button. */
    menuTitle?: string;
    items: readonly InsertMenuItem[];
    disabled: boolean;
    /** The split button's face can be disabled apart from its chevron. */
    primaryDisabled?: boolean;
    menuLabel: string;
}
export interface InsertMenu {
    el: HTMLElement;
    /** The control that opens the menu (the chevron of a split button). */
    trigger: HTMLButtonElement;
    sync(view: InsertMenuView): void;
    close(): void;
    isOpen(): boolean;
    place(): void;
}
/** Click, Enter/Space and arrow-key menu; replaces the hover-only per-binding popups. */
export declare function createInsertMenu(doc: Document, control: string, icon: string, pick: (id: string) => void, options?: InsertMenuOptions): InsertMenu;
//# sourceMappingURL=ribbon-insert-dom.d.ts.map