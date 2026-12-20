import { type PropertyValues } from 'lit';
import { TeamsLitElement } from '../i18n/lit-element.js';
import { type NotificationSettings, type TeamsServerConfig, type ThreadFollowSettings } from 'ooxml-core/teams';
import { type ChatDensity } from './settings-density.js';
export { iceToText, parseIceLines } from './settings-connection.js';
export type TeamsTheme = 'system' | 'light' | 'dark';
/**
 * `<teams-settings .config=${cfg} open>`. Emits `teams-settings-apply` `{ config }` and
 * `teams-settings-close` `{}`.
 */
export declare class TeamsSettings extends TeamsLitElement {
    static styles: import("lit").CSSResult[];
    static properties: {
        config: {
            attribute: boolean;
        };
        open: {
            type: BooleanConstructor;
            reflect: boolean;
        };
        embedded: {
            type: BooleanConstructor;
            reflect: boolean;
        };
        issues: {
            state: boolean;
        };
        category: {
            state: boolean;
        };
        theme: {
            attribute: boolean;
        };
        followSettings: {
            attribute: boolean;
        };
        notificationSettings: {
            attribute: boolean;
        };
        userName: {
            attribute: boolean;
        };
        fileOpenPreference: {
            attribute: boolean;
        };
        chatDensity: {
            attribute: boolean;
        };
        showAppNames: {
            attribute: boolean;
        };
        query: {
            state: boolean;
        };
    };
    config: TeamsServerConfig;
    open: boolean;
    /** Render a modeless settings page inside the host workspace. */
    embedded: boolean;
    issues: string[];
    category: string;
    theme: TeamsTheme;
    followSettings: ThreadFollowSettings;
    notificationSettings: NotificationSettings;
    userName: string;
    fileOpenPreference: 'teams' | 'browser';
    chatDensity: ChatDensity;
    showAppNames: boolean;
    query: string;
    constructor();
    protected willUpdate(changed: PropertyValues<this>): void;
    protected updated(changed: PropertyValues<this>): void;
    private field;
    private apply;
    private close;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineTeamsSettings: import("../../index.js").Definer;
