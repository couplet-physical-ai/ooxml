import { type PropertyValues } from 'lit';
import { TeamsLitElement } from '../i18n/lit-element.js';
import { type FileEntry, type TeamsClient } from 'ooxml-core/teams';
export declare class TeamsFileActions extends TeamsLitElement {
    static styles: import("lit").CSSResult;
    static properties: {
        file: {
            attribute: boolean;
        };
        client: {
            attribute: boolean;
        };
        busy: {
            state: boolean;
        };
        error: {
            state: boolean;
        };
        copied: {
            state: boolean;
        };
        copyUrl: {
            state: boolean;
        };
        menuOpen: {
            state: boolean;
        };
    };
    file: FileEntry | null;
    client: TeamsClient | null;
    busy: boolean;
    error: string;
    copied: boolean;
    copyUrl: string;
    menuOpen: boolean;
    private abort;
    private toggleMenu;
    constructor();
    disconnectedCallback(): void;
    protected willUpdate(changed: PropertyValues<this>): void;
    private open;
    private transfer;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineTeamsFileActions: import("../../index.js").Definer;
