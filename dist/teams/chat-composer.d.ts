import { type PropertyValues } from 'lit';
import { TeamsElement } from './base.js';
import { type ChatDraft, type MentionQuery, type MentionTarget } from 'ooxml-core/teams';
/** The detail of `office-chat-send`: the draft plus the people picked with @. */
export interface ChatSendDetail {
    text: string;
    files: ChatDraft['files'];
    mentions?: MentionTarget[];
}
export declare const EMOJI: readonly ['😀', '😄', '😂', '🙂', '😉', '😍', '🤔', '😮', '😢', '😡', '👍', '👎', '👏', '🙏', '💪', '🎉', '🔥', '❤️', '✅', '👀'];
/**
 * The compose box: a growing text area, attach and emoji buttons, reply or edit banner and a
 * typing line. Enter sends, Shift+Enter adds a line. Properties: `typing` (names), `replyingTo`
 * (a label or null), `editing` (true while editing), `disabled`, `placeholder`, and `value`.
 * Events: `office-chat-draft` `{ text, files, missingFiles }` after a user change,
 * `office-chat-send` `{ text, files, mentions }`, `office-chat-typing` `{}` (throttled) and
 * `office-chat-cancel` `{}` (the banner's close button or Escape). File bytes are never read here:
 * the host stores them wherever its server says and posts a link.
 *
 * Typing `@` opens a people picker over `mentionTargets` (people, then @channel and @team): it
 * filters as you type, Up / Down move, Enter or Tab insert `@Name`, Escape closes it. The people
 * picked go out as `mentions` with the text.
 */
export declare class OfficeUiChatComposer extends TeamsElement {
    static styles: import("lit").CSSResult[];
    static properties: {
        typing: {
            attribute: boolean;
        };
        replyingTo: {
            attribute: boolean;
        };
        editing: {
            type: BooleanConstructor;
        };
        disabled: {
            type: BooleanConstructor;
            reflect: boolean;
        };
        placeholder: {
            type: StringConstructor;
        };
        focusShortcut: {
            attribute: boolean;
        };
        value: {
            type: StringConstructor;
        };
        files: {
            state: boolean;
        };
        missingFiles: {
            attribute: boolean;
        };
        emojiOpen: {
            state: boolean;
        };
        mentionTargets: {
            attribute: boolean;
        };
        picker: {
            state: boolean;
        };
        pickerIndex: {
            state: boolean;
        };
    };
    typing: string[];
    replyingTo: string | null;
    editing: boolean;
    disabled: boolean;
    placeholder: string;
    focusShortcut: boolean;
    value: string;
    files: ChatDraft['files'];
    missingFiles: string[];
    emojiOpen: boolean;
    mentionTargets: MentionTarget[];
    picker: MentionQuery | null;
    pickerIndex: number;
    private inserted;
    private lastTyping;
    constructor();
    private focusMessage;
    private resizeMessage;
    protected updated(changed: PropertyValues<this>): void;
    private get canSend();
    private submit;
    private onInput;
    /** Open the picker while the caret sits in an `@query` that somebody matches. */
    private syncPicker;
    private pickerOptions;
    private chooseMention;
    /** Picker keys; true when the key was used. */
    private pickerKey;
    private onEmojiKeydown;
    private onKeydown;
    private pick;
    private addFiles;
    private saveDraft;
    private typingLine;
    private mentionList;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineChatComposer: import("../index.js").Definer;
