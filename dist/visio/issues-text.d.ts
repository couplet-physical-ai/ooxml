import { type VisioLocale } from './ribbon-locale.js';
export type Translate = (text: string, values?: Record<string, string | number>) => string;
/** Loads the Issues window's translations; English needs none. */
export declare function loadIssuesStrings(locale: VisioLocale): Promise<void>;
/** Whether `locale` reads as itself, not as English. */
export declare const hasIssuesStrings: (locale: VisioLocale) => boolean;
export declare const issuesText: (locale: VisioLocale) => Translate;
