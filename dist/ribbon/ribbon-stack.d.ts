import { OfficeElement } from '../base.js';
/**
 * Layout for small ribbon commands: a column (Office's three-row stack of Cut, Copy and Format
 * Painter) or, with `orientation="horizontal"`, a row (Bold, Italic, Underline). Not a group.
 */
export declare class OfficeUiRibbonStack extends OfficeElement {
    static styles: import("lit").CSSResult[];
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineRibbonStack: import("../index.js").Definer;
