import { type CSSResult, type PropertyDeclarations, type PropertyValues } from 'lit';
import type { MessageParams } from 'ooxml-core/i18n';
import { OfficeElement } from '../base.js';
import { LOCALE_HOST } from './i18n/runtime.js';
import { type TeamsI18n, type TeamsKey, type TeamsPluralKey } from './i18n/translator.js';
/** An element's style list: the shared control base, the team reset and its own .css file. */
export declare const withStyles: (css: string) => CSSResult[];
/**
 * Base of the team-workspace elements. They keep Lit's batched (asynchronous) updates: a host
 * awaits `updateComplete`, and a chat list redraws once however many properties it sets.
 *
 * Every element has a `locale` (see `./i18n`): set it on the element, or leave it empty to take
 * the enclosing Teams element's. `t` and `tn` translate in it.
 */
export declare class TeamsElement extends OfficeElement {
    static syncUpdates: boolean;
    static properties: PropertyDeclarations;
    /** A BCP 47 tag (`de`, `zh-CN`); empty inherits the enclosing Teams element's, else English. */
    locale: string;
    constructor();
    get [LOCALE_HOST](): true;
    protected get i18n(): TeamsI18n;
    protected t(key: TeamsKey, params?: MessageParams): string;
    protected tn(key: TeamsPluralKey, count: number, params?: MessageParams): string;
    /** The accessible name of the host element itself, rewritten with every update. */
    protected hostLabel(): string | undefined;
    connectedCallback(): void;
    protected update(changed: PropertyValues): void;
}
/** A stable colour per id, so one person looks the same in every list. */
export declare function colorFor(id: string): string;
export declare function formatTime(ts: number, locale?: string): string;
/** Whether a time is today, yesterday or earlier, in the viewer's zone. */
export declare function dayKind(ts: number, now?: number): 'today' | 'yesterday' | 'other';
/** "Today", "Yesterday" or a date, for the separators between days in a conversation. */
export declare function dayLabel(ts: number, now?: number, locale?: string): string;
export declare function formatSize(bytes?: number, locale?: string): string;
/** Distinguish meeting endpoints spanning a local UTC-offset change without adding clutter otherwise. */
export declare function formatMeetingTimes(start: number, end: number, locale?: string, zone?: string): [start: string, end: string];
/** "Thu, Oct 15, 2:00 PM - 3:00 PM" in the viewer's zone (the end shows its date when it differs). */
export declare function formatWhen(start: number, end: number, locale?: string, zone?: string): string;
