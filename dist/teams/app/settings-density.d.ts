import { type TeamsI18n } from '../i18n/translator.js';
export type ChatDensity = 'comfy' | 'compact';
/** Native radios retain keyboard and screen-reader behavior. */
export declare function densityChoices(density: ChatDensity, change: (density: ChatDensity) => void, i18n?: TeamsI18n): import("lit").TemplateResult<1>;
