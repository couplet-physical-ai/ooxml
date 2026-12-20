import { type TemplateResult } from 'lit';
import { type Mention } from 'ooxml-core/teams';
import { TeamsElement } from './base.js';
export interface ChatAttachment {
    name: string;
    kind: 'docx' | 'xlsx' | 'pptx' | 'vsdx' | 'other';
    size?: number;
    url?: string;
}
export interface ChatMessage {
    id: string;
    authorId: string;
    authorName: string;
    text: string;
    ts: number;
    editedAt?: number;
    deleted?: boolean;
    /** An app notice (someone joined or left): shown as a centred line, not a bubble. */
    system?: boolean;
    /** A meeting card: the scheduled meeting this message announces. */
    meetingId?: string;
    replyTo?: string;
    tabId?: string;
    attachments?: ChatAttachment[];
    /** @mentions as ranges of `text`; messages from older clients have none. */
    mentions?: Mention[];
    reactions?: Record<string, string[]>;
}
/** What a meeting card shows; a card whose meeting is missing reads as canceled. */
export interface MeetingCard {
    title: string;
    start: number;
    end: number;
    live: boolean;
}
export declare const QUICK_REACTIONS: readonly ['👍', '❤️', '😂', '😮', '😢', '🎉'];
/**
 * The conversation: messages as Teams-style bubbles with day separators, quoted replies,
 * reaction pills, Office file cards and a hover toolbar. Properties: `messages`, `selfId`,
 * `pinnedIds` (messages shown with a pin and an Unpin action instead of Pin). @mentions are
 * highlighted; those that address `selfId` (or everyone) are emphasised and mark the message.
 * Events (bubbling, composed): `office-chat-react` `{ messageId, emoji }` (toggle),
 * `office-chat-reply` / `office-chat-edit` / `office-chat-delete` / `office-chat-pin` /
 * `office-chat-unpin` `{ messageId }` and
 * `office-chat-open-file` `{ attachment }`, `office-chat-open-tab` `{ tabId }`, and
 * `office-chat-meeting` `{ meetingId, action: 'join' | 'open' }` from a meeting card (`meetings`).
 * Message text is always rendered as text.
 */
export declare class OfficeUiChatList extends TeamsElement {
    static styles: import("lit").CSSResult[];
    static properties: {
        messages: {
            attribute: boolean;
        };
        selfId: {
            type: StringConstructor;
            attribute: string;
        };
        replyCounts: {
            attribute: boolean;
        };
        pinnedIds: {
            attribute: boolean;
        };
        highlightId: {
            type: StringConstructor;
            attribute: string;
        };
        meetings: {
            attribute: boolean;
        };
        moderator: {
            type: BooleanConstructor;
        };
    };
    messages: ChatMessage[];
    selfId: string;
    replyCounts: Record<string, number>;
    pinnedIds: readonly string[];
    /** A message to flash briefly, for example one opened from the Activity feed. */
    highlightId: string;
    /** Meeting cards by meeting id (the meetings in the person's calendar). */
    meetings: Record<string, MeetingCard>;
    /** The signed-in person moderates: others' messages get a Hide action (the server enforces). */
    moderator: boolean;
    private stickToBottom;
    constructor();
    connectedCallback(): void;
    /** Focus the most recent message, or the first message in the given sibling direction. */
    focusMessage(start?: Element | null, direction?: 'previousElementSibling' | 'nextElementSibling'): boolean;
    private readonly handleMessageKey;
    protected hostLabel(): string;
    protected updated(): void;
    protected render(): TemplateResult<1>;
    private message;
    /** Plain runs and highlighted mentions (the name without its `@`, as in Teams), with no whitespace between them. */
    private body;
    private meetingCard;
    private toolbar;
    private pinMark;
    private pinButton;
    private files;
}
export declare const defineChatList: import("../index.js").Definer;
