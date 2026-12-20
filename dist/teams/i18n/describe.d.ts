import type { ActivityItem } from 'ooxml-core/teams';
import type { TeamsI18n } from './translator.js';
/** The line an Activity item shows ("Ada mentioned you in # General"), in the display locale. */
export declare function describeActivityIn(item: ActivityItem, i18n: TeamsI18n): string;
