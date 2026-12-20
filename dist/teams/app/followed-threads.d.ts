import type { FollowedThread, TeamsClient, TeamsState } from 'ooxml-core/teams';
import { type TeamsI18n } from '../i18n/translator.js';
export declare function followedThreads(state: TeamsState, client: TeamsClient, open: (thread: FollowedThread) => void, unreadOnly: boolean, filter: (unreadOnly: boolean) => void, i18n?: TeamsI18n): import("lit").TemplateResult<1>;
