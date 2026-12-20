import { type TeamsI18n } from '../i18n/translator.js';
import type { TeamsTheme } from './teams-settings.js';
/** Decorative workspace previews accompany the existing theme buttons. */
export declare function themeChoices(current: TeamsTheme, change: (theme: TeamsTheme) => void, i18n?: TeamsI18n): import("lit").TemplateResult<1>;
