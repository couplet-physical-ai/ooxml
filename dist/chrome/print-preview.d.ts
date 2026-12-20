import { type PropertyValues } from 'lit';
import { OfficeElement } from '../base.js';
export type OfficePrintPreviewPageEvent = CustomEvent<{
    index: number;
}>;
/**
 * `<office-ui-print-preview>`: the Print page's paper preview with page navigation. Set `pages`
 * to rendered nodes (for example the SVG of each page); the element shows a deep clone of the
 * current one with `tabindex` and inline `style` removed, so the preview is inert and never
 * parses markup. `index` selects the page; the arrows emit `office-print-preview-page`.
 * Attributes: `label` (default "Print preview"), `empty-label`.
 */
export declare class OfficeUiPrintPreview extends OfficeElement {
    static styles: import("lit").CSSResult[];
    static properties: {
        label: {
            type: StringConstructor;
        };
        emptyLabel: {
            attribute: string;
            type: StringConstructor;
        };
    };
    label: string | null;
    emptyLabel: string | null;
    private list;
    private current;
    private clone;
    constructor();
    get pages(): readonly Node[];
    set pages(value: readonly Node[]);
    get index(): number;
    set index(value: number);
    private go;
    /** The shown page is an inert copy: no tabindex, no inline style. */
    protected willUpdate(changed: PropertyValues<this>): void;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const definePrintPreview: import("../index.js").Definer;
