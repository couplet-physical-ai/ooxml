import { type TemplateResult } from 'lit';
import { TeamsElement } from '../base.js';
/** Style list of a dialog: the shared frame, then the dialog's own sheet. */
export declare const dialogStyles: (own?: string) => import("lit").CSSResult[];
export declare class TeamsDialog extends TeamsElement {
    static properties: {
        open: {
            type: BooleanConstructor;
            reflect: boolean;
        };
    };
    open: boolean;
    constructor();
    protected updated(): void;
    protected requestClose(): void;
    /** The dialog frame with a title and a close button around `body`. */
    protected frame(title: string, body: TemplateResult, closeLabel?: string): TemplateResult<1>;
}
