import type { DraftContext, TeamsClient, TeamsState } from 'ooxml-core/teams';
import { type TeamsI18n } from '../i18n/translator.js';
export declare function draftList(state: TeamsState, client: TeamsClient, open: (context: DraftContext) => void, i18n?: TeamsI18n): import("lit").TemplateResult<1>;
