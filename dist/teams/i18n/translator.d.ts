import { type MessageDictionary, type MessageParams, type OfficeLocale } from 'ooxml-core/i18n';
import { en } from './locales/en.js';
export type TeamsLocale = OfficeLocale;
export declare const TEAMS_LOCALES: readonly ["en", "fr", "de", "es", "zh-CN"];
/** Every key of the English dictionary, the contract of all locales. */
export type TeamsKey = keyof typeof en;
/** A plural message is stored as `<name>.one` and `<name>.other`; this is the shared `<name>`. */
export type TeamsPluralKey = TeamsKey extends infer K ? K extends `${infer Name}.other` ? Name : never : never;
export type TeamsTranslate = (key: TeamsKey, params?: MessageParams) => string;
export type TeamsPlural = (key: TeamsPluralKey, count: number, params?: MessageParams) => string;
export interface TeamsI18n {
    /** The resolved display locale (`en` when none was asked for). */
    readonly locale: TeamsLocale;
    /**
     * The locale `Intl` formats dates and numbers in. Undefined while no locale was asked for, so
     * a host that never sets one keeps the browser's own date and time conventions.
     */
    readonly intl: string | undefined;
    readonly t: TeamsTranslate;
    /** `tn('chat.replies', 3)` picks `chat.replies.one` or `.other` by the locale's plural rules. */
    readonly tn: TeamsPlural;
}
/**
 * Every locale's dictionary. Another language reads as English until `loadTeamsMessages` has
 * loaded it, so an English workspace never downloads the translations.
 */
export declare const TEAMS_MESSAGES: Readonly<Record<TeamsLocale, MessageDictionary>>;
/** Whether a locale's dictionary has loaded (English always has). */
export declare function hasTeamsMessages(locale: TeamsLocale): boolean;
/**
 * Loads one language's dictionary, once; translators made before it arrived are dropped so the
 * next `teamsI18n` call speaks it. A failed load keeps English and is retried on the next call.
 */
export declare function loadTeamsMessages(locale: TeamsLocale): Promise<void>;
/**
 * Starts loading the dictionary of the locale `tag` names when it has not loaded, and calls
 * `loaded` once it has (an element renders again). English and loaded locales do nothing.
 */
export declare function requestTeamsMessages(tag: string | null | undefined, loaded: () => void): void;
/** Maps any BCP 47 tag (`de-AT`, `zh-Hans`, `fr_CA`) to a shipped locale, else English. */
export declare function normalizeTeamsLocale(input: string | null | undefined): TeamsLocale;
/** The translator for a locale tag. Cached; an empty tag means English with the browser's dates. */
export declare function teamsI18n(input?: string | null): TeamsI18n;
