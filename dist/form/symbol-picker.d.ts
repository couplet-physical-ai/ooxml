import { OfficeElement } from '../base.js';
/** Common symbols, in the spirit of Office's Symbol gallery. Language-neutral glyphs only. */
export declare const OFFICE_SYMBOLS: readonly string[];
export { parseOfficeSymbolCode } from 'ooxml-core/text';
/**
 * `<office-ui-symbol-picker>`: a grid of common symbols plus a character-code field, as in
 * Office's Insert > Symbol. `symbols` replaces the grid (default `OFFICE_SYMBOLS`), `label` names
 * the group, `disabled` disables everything. Choosing a symbol or inserting a valid code emits
 * `office-symbol-pick` with `{ symbol, code }` (`code` is `U+XXXX`). Document text is never touched.
 */
export declare class OfficeUiSymbolPicker extends OfficeElement {
    static styles: import("lit").CSSResult[];
    static properties: {
        symbols: {
            attribute: boolean;
        };
        label: {
            type: StringConstructor;
        };
        fontLabel: {
            type: StringConstructor;
        };
        disabled: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
        };
        code: {
            state: boolean;
        };
        font: {
            state: boolean;
        };
    };
    symbols: readonly string[];
    label: string | null;
    fontLabel: string | null;
    disabled: boolean;
    code: string;
    font: string;
    constructor();
    private pick;
    private onCode;
    private insertCode;
    protected willUpdate(): void;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineSymbolPicker: import("../index.js").Definer;
/** Opens the common symbol gallery without changing the document selection. */
export declare function pickOfficeSymbol(host: HTMLElement, labels: {
    heading: string;
    close: string;
    font?: string;
}): Promise<string | undefined>;
