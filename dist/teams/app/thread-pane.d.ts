import { nothing } from 'lit';
import type { Attachment, TeamsClient, TeamsState } from 'ooxml-core/teams';
import { type TeamsI18n } from '../i18n/translator.js';
/** A thread shares the existing message controls and core actions. No document mapping lives here. */
export declare function threadPane(state: TeamsState, client: TeamsClient, openFile: (attachment: Attachment) => void, close: () => void, highlightId?: string, i18n?: TeamsI18n): typeof nothing | import("lit").TemplateResult<1>;
