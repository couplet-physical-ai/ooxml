import { type PropertyValues } from 'lit';
import { TeamsElement } from './base.js';
export interface RailItem {
    id: string;
    label: string;
    /** An icon name from the ooxml-ui icon registry (`chat`, `users`, `phone`, `folder`, ...). */
    icon: string;
    badge?: number;
    /** Label for the compact bottom bar, where space is tight. */
    shortLabel?: string;
    /** On the phone bottom bar this item lives in the More sheet instead of the bar. */
    secondary?: boolean;
}
/**
 * The narrow app bar on the far left (Chat, Teams, Calls, Files); below 56em a bottom navigation
 * bar showing the primary items plus More, which opens a sheet with the `secondary` ones (their
 * unread badges are carried to More). Properties: `items`, `selected`, `hideLabels` (default
 * false). Hidden labels retain accessible names and tooltips. Emits `office-rail-select` `{ id }`.
 */
export declare class OfficeUiAppRail extends TeamsElement {
    static styles: import("lit").CSSResult[];
    static properties: {
        items: {
            attribute: boolean;
        };
        selected: {
            type: StringConstructor;
        };
        hideLabels: {
            type: BooleanConstructor;
            attribute: string;
            reflect: boolean;
        };
        moreOpen: {
            state: boolean;
        };
    };
    items: RailItem[];
    selected: string;
    hideLabels: boolean;
    moreOpen: boolean;
    constructor();
    connectedCallback(): void;
    protected hostLabel(): string;
    protected updated(changed: PropertyValues<this>): void;
    private closeMore;
    private select;
    protected render(): import("lit").TemplateResult<1>;
    private button;
}
export declare const defineAppRail: import("../index.js").Definer;
