import { nothing } from 'lit';
import { type TeamsI18n } from '../i18n/translator.js';
/** Render core tokens as Lit text bindings. Never insert peer-provided HTML. */
export declare function markdownPreview(source: string, base: string, i18n?: TeamsI18n): (typeof nothing | import("lit").TemplateResult<1>)[];
