import { type PropertyValues } from 'lit';
import { TeamsLitElement } from '../i18n/lit-element.js';
/** Standard channel creation. The host owns the client and checks unsaved Office content. */
export declare class TeamsCreateChannelDialog extends TeamsLitElement {
    static styles: import("lit").CSSResult;
    static properties: {
        open: {
            type: BooleanConstructor;
            reflect: boolean;
        };
        create: {
            attribute: boolean;
        };
        name: {
            state: boolean;
        };
        description: {
            state: boolean;
        };
        issue: {
            state: boolean;
        };
    };
    open: boolean;
    create: ((name: string, description: string) => boolean) | undefined;
    name: string;
    description: string;
    issue: 'enterName' | 'notCreated' | undefined;
    constructor();
    protected willUpdate(changed: PropertyValues<this>): void;
    protected updated(): void;
    private close;
    private submit;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineTeamsCreateChannelDialog: import("../../index.js").Definer;
