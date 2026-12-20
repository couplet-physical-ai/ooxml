import { type TeamsI18n } from '../i18n/translator.js';
export declare const SETTINGS_CATEGORIES: readonly [readonly ["general", "settings.general"], readonly ["appearance", "settings.appearance"], readonly ["notifications", "settings.notifications"], readonly ["files", "settings.files"], readonly ["connection", "settings.connection"]];
export type SettingsCategory = (typeof SETTINGS_CATEGORIES)[number][0];
export interface SettingTopic {
    category: SettingsCategory;
    title: string;
    description: string;
}
/** The label of a settings category, in the display language. */
export declare const categoryLabel: (category: SettingsCategory, i18n: TeamsI18n) => string;
export declare function settingsSearch(query: string, select: (topic: SettingTopic) => void, i18n?: TeamsI18n): import("lit").TemplateResult<1>;
