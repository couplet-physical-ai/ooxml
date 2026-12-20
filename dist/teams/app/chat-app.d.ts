import { type ChatView, type MeetingView } from 'ooxml-core/teams';
import type { MeetingCard } from '../chat-list.js';
import { type TeamsI18n } from '../i18n/translator.js';
export interface ChatHeaderHandlers {
    back: () => void;
    call: () => void;
    people: () => void;
}
/** The header above a chat's messages: who it is with, presence, Call and People. */
export declare function chatHeader(chat: ChatView, on: ChatHeaderHandlers, i18n?: TeamsI18n): import("lit").TemplateResult<1>;
/** Meeting cards for the chat list: each meeting's next occurrence (or its start once over). */
export declare function meetingCards(meetings: readonly MeetingView[], now: number): Record<string, MeetingCard>;
