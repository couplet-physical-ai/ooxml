import { type CollaborationOptions, type CollaborationState, type ShareFields, type ShareLocation } from 'ooxml-core/collab/light';
import { OfficeElement } from '../base.js';
import { type OfficeShareDialogLabels } from './share-dialog-locales.js';
/** `office-share-start`: the user asked to start or join; the host sets `collaboration`. */
export type OfficeShareStartEvent = CustomEvent<{
    options: CollaborationOptions;
}>;
type View = 'create' | 'join';
/**
 * `<office-ui-share-dialog>`: the Share dialog of every product. Not sharing, it offers two tabs:
 * start a session (session name, your name, an optional server) or join one (an invitation link or
 * a session name). Sharing, it shows the connection, the invitation link with Copy, the session's
 * server and the people in it, and Stop sharing. The form logic is `ooxml-core/collab`'s share
 * helpers; the session belongs to the host editor, which sets `state` from its
 * `collaborationState` after every `collaboration-change`.
 *
 * Properties: `open`, `state`, `defaults` (`{ roomId, userName, serverUrl }`; a missing room gets a
 * fresh `room-prefix` name), `invitation` (opens on the join tab with it filled in), `location`
 * (the page invitation links point at; `window.location` by default), `labels` (translated, see
 * `shareDialogLabels`), `error` (shown under the form, e.g. a failed start), `note` (what the
 * product shares) and `no-server` (hides the server field: the host decides it).
 * Events: `office-share-start` `{ options }`, `office-share-stop` and `office-share-close`.
 */
export declare class OfficeUiShareDialog extends OfficeElement {
    static startEvent: string;
    static stopEvent: string;
    static closeEvent: string;
    static styles: import("lit").CSSResult[];
    static properties: {
        open: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
        };
        state: {
            attribute: boolean;
        };
        defaults: {
            attribute: boolean;
        };
        invitation: {
            type: StringConstructor;
        };
        location: {
            attribute: boolean;
        };
        labels: {
            attribute: boolean;
        };
        error: {
            type: StringConstructor;
        };
        note: {
            type: StringConstructor;
        };
        noServer: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
            attribute: string;
        };
        roomPrefix: {
            attribute: string;
            type: StringConstructor;
        };
        view: {
            state: boolean;
        };
        fields: {
            state: boolean;
        };
        joinText: {
            state: boolean;
        };
        copied: {
            state: boolean;
        };
    };
    open: boolean;
    state: CollaborationState;
    defaults: Partial<ShareFields>;
    invitation: string;
    location: ShareLocation | null;
    labels: Partial<OfficeShareDialogLabels>;
    error: string;
    note: string;
    noServer: boolean;
    roomPrefix: string;
    view: View;
    fields: ShareFields;
    joinText: string;
    copied: boolean;
    /** The server of the session this dialog started, for its invitation link. */
    private sessionServer;
    private wasOpen;
    constructor();
    private get text();
    /** Seed the form each time the dialog opens, so it never shows a stale session name. */
    protected willUpdate(): void;
    /** The options the current form describes, or null while it is incomplete. */
    formOptions(): CollaborationOptions | null;
    /** The invitation link of the live session, or '' when not sharing. */
    invitationLink(): string;
    private submit;
    private close;
    private copy;
    private edit;
    private status;
    private field;
    private renderForm;
    private renderActive;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineShareDialog: import("../index.js").Definer;
export {};
