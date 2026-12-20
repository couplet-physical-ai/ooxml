import { OfficeElement } from '../base.js';
export interface OfficePasteOption {
    /** Echoed back as `format` in the request event. */
    id: string;
    /** Translated label. */
    label: string;
}
export interface OfficePasteOptionsState {
    /** Right edge of the pasted object in viewport pixels. */
    left: number;
    /** Bottom edge of the pasted object in viewport pixels. */
    top: number;
    options: readonly OfficePasteOption[];
    /** Toolbar accessible name. */
    label?: string;
}
/**
 * `<office-ui-paste-options>`: the Paste Options strip Word, Excel and PowerPoint offer after a
 * paste, anchored one `--office-space-1` step past the pasted object's bottom-right corner (the
 * host is the fixed box). A choice emits `office-paste-options-request` `{ format }` then
 * `office-paste-options-dismiss`; the first pointerdown or keydown outside (Escape inside too)
 * dismisses, armed one task after connecting so the paste gesture does not. Text arrives
 * translated; event names and the test id prefix are static fields a product subclass may override.
 */
export declare class OfficeUiPasteOptions extends OfficeElement {
    static requestEvent: string;
    static dismissEvent: string;
    static testIdPrefix: string;
    static styles: import("lit").CSSResult[];
    private model;
    get state(): OfficePasteOptionsState;
    set state(value: OfficePasteOptionsState);
    private disarm;
    private dismiss;
    connectedCallback(): void;
    disconnectedCallback(): void;
    private choose;
    protected willUpdate(): void;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const definePasteOptions: import("../index.js").Definer;
