import { LitElement, type PropertyDeclarations, type PropertyValues } from 'lit';
import type { MessageParams } from 'ooxml-core/i18n';
import { LOCALE_HOST } from './runtime.js';
import { type TeamsI18n, type TeamsKey, type TeamsPluralKey } from './translator.js';
export declare class TeamsLitElement extends LitElement {
    static properties: PropertyDeclarations;
    /** A BCP 47 tag; empty inherits the enclosing Teams element's, else English. */
    locale: string;
    constructor();
    get [LOCALE_HOST](): true;
    protected get i18n(): TeamsI18n;
    protected t(key: TeamsKey, params?: MessageParams): string;
    protected tn(key: TeamsPluralKey, count: number, params?: MessageParams): string;
    connectedCallback(): void;
    protected update(changed: PropertyValues): void;
}
