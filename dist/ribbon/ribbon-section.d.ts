import { OfficeElement } from '../base.js';
/** One ribbon command, translated. Booleans map to the command element's attributes. */
export interface OfficeRibbonCommandView {
    id: string;
    label: string;
    /** ScreenTip; defaults to `label`. */
    title?: string | undefined;
    icon: string;
    badge?: string | number | undefined;
    /** `large`, `small` or `icon`; omitted leaves the command element's default. */
    size?: string | undefined;
    disabled?: boolean | undefined;
    active?: boolean | undefined;
    compact?: boolean | undefined;
    hidden?: boolean | undefined;
    caret?: boolean | undefined;
    /** Toggle state; undefined means not a toggle. */
    pressed?: boolean | undefined;
    /** Menu state; undefined means no menu. */
    expanded?: boolean | undefined;
    /** Stack commands with the same column number vertically. */
    column?: number | undefined;
}
export interface OfficeRibbonGroupView {
    id: string;
    label: string;
    commands: readonly OfficeRibbonCommandView[];
}
/**
 * `<office-ui-ribbon-section>`: a run of ribbon groups from data. Set `groups`
 * (`OfficeRibbonGroupView[]`); groups and commands are keyed by id and patched in place, so a
 * focused command and every customization id survive updates. Commands with a `column` stack
 * vertically. Children are real `office-ui-ribbon-group` and `office-ui-button` elements in the
 * light DOM, so their events (`office-command` and so on) bubble as usual. Static `groupTag`,
 * `commandTag`, `groupIdAttribute` and `commandIdAttribute` let a product keep its aliases.
 */
export declare class OfficeUiRibbonSection extends OfficeElement {
    #private;
    static styles: import("lit").CSSResult[];
    static groupTag: string;
    static commandTag: string;
    static groupIdAttribute: string;
    static commandIdAttribute: string;
    protected render(): import("lit").TemplateResult<1>;
    get groups(): readonly OfficeRibbonGroupView[];
    set groups(value: readonly OfficeRibbonGroupView[] | null | undefined);
    connectedCallback(): void;
}
export declare const defineRibbonSection: import("../index.js").Definer;
