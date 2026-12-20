import type { ContactView } from 'ooxml-core/teams';
import { TeamsElement } from './base.js';
/**
 * Pick people from the workspace roster: a search box and a list of checkable people with their
 * presence. Properties: `contacts` (core `ContactView[]`), `selected` (user ids), `exclude`
 * (user ids not offered, for example people already in the chat), `label`.
 * Emits `office-people-change` `{ selected }` on every toggle.
 */
export declare class OfficeUiPeoplePicker extends TeamsElement {
    static styles: import("lit").CSSResult[];
    static properties: {
        contacts: {
            attribute: boolean;
        };
        selected: {
            attribute: boolean;
        };
        exclude: {
            attribute: boolean;
        };
        label: {
            type: StringConstructor;
        };
        query: {
            state: boolean;
        };
    };
    contacts: ContactView[];
    selected: readonly string[];
    exclude: readonly string[];
    label: string;
    query: string;
    constructor();
    private toggle;
    private removeChosen;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const definePeoplePicker: import("../index.js").Definer;
