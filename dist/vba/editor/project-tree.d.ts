import { type PropertyValues, type TemplateResult } from 'lit';
import { OfficeElement } from '../../controls.js';
import { type VbaUiStrings } from '../strings/index.js';
import type { VbaEditorProject } from '../types.js';
/** The tree's events: `{ module }` (a module id). */
export declare const VBA_TREE_EVENTS: {
    readonly select: 'office-vba-module-select';
    readonly open: 'office-vba-module-open';
};
/**
 * `<office-ui-vba-project-tree>`: the Project Explorer. The project is the root; under it a
 * folder per `project.groups` entry that has modules (the host names them: "Microsoft Excel
 * Objects", "Modules"...), then the modules. A WAI-ARIA tree with one Tab stop: Up and Down walk
 * the visible rows, Right opens a folder or enters it, Left closes it or goes to its parent, Home
 * and End jump. A click or moving onto a module selects it (`office-vba-module-select`); Enter or
 * a double click opens its code (`office-vba-module-open`), or opens and closes a folder, as does
 * a click on its arrow. Only the rows in view are drawn, so a project of thousands of modules
 * scrolls and walks as fast as a small one. A locked project shows the root alone.
 */
export declare class OfficeUiVbaProjectTree extends OfficeElement {
    static styles: import("lit").CSSResult[];
    static properties: {
        project: {
            attribute: boolean;
        };
        selected: {
            type: StringConstructor;
        };
        locale: {
            type: StringConstructor;
        };
        strings: {
            attribute: boolean;
        };
        collapsed: {
            state: boolean;
        };
        focusId: {
            state: boolean;
        };
    };
    project: VbaEditorProject | null;
    selected: string;
    locale: string;
    strings: Partial<VbaUiStrings> | null;
    collapsed: ReadonlySet<string>;
    focusId: string;
    private rowHeight;
    private drawn;
    constructor();
    private rows;
    private toggle;
    private moveTo;
    /** A drawn row by id (compared, not put in a selector: an id may hold any character). */
    private rowElement;
    /** Enter or a double click: open a module's code, or open or close a folder. */
    private activate;
    private onKey;
    private onScroll;
    /** The row that holds the Tab stop: the focused one, else the selected module, else the root. */
    private current;
    private label;
    protected updated(changed: PropertyValues<this>): void;
    protected render(): TemplateResult<1>;
}
export declare const defineVbaProjectTree: import("../../index.js").Definer;
