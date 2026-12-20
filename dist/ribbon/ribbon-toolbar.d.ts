import { OfficeElement } from '../base.js';
/**
 * `role="toolbar"` container. Left/Right/Home/End move focus between enabled direct or
 * group-nested controls (Up/Down instead when `aria-orientation="vertical"`).
 * All items stay in the tab order: roving tabindex is not implemented yet.
 */
export declare class OfficeUiToolbar extends OfficeElement {
    static styles: import("lit").CSSResult[];
    constructor();
    private items;
    private onKey;
    protected willUpdate(): void;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineToolbar: import("../index.js").Definer;
