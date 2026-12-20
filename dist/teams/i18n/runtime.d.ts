import { type TeamsI18n } from './translator.js';
export declare const LOCALE_HOST: unique symbol;
/** An element that has a `locale` and takes part in locale inheritance. */
export interface LocaleHost extends HTMLElement {
    locale: string;
    readonly [LOCALE_HOST]: true;
    readonly renderRoot: HTMLElement | DocumentFragment;
}
/** Take the nearest ancestor's locale unless this element was given one. */
export declare function inheritLocale(el: LocaleHost): void;
/** Hand a changed locale to the locale hosts this element rendered. */
export declare function pushLocale(host: LocaleHost): void;
export declare const i18nOf: (host: {
    locale: string;
}) => TeamsI18n;
