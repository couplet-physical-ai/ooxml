import { type PropertyValues } from 'lit';
import { TeamsLitElement } from '../i18n/lit-element.js';
import { type ActivityFilter, type ActivityItem, type FileUploader, type OfficeKind, type TeamsClient, type TeamsServerConfig, type TeamsState } from 'ooxml-core/teams';
import { type FileEmbeds } from './content-preview.js';
import { type TeamsTheme } from './teams-settings.js';
import { type Identity } from './storage.js';
export type { FileUploader } from 'ooxml-core/teams';
export interface OpenFileDetail {
    /** Channel captured when content opens, so saving cannot target a later selection. */
    channelId?: string;
    attachment: {
        name: string;
        kind: OfficeKind;
        size?: number | undefined;
        url?: string | undefined;
        mime?: string | undefined;
    };
    /** The resolved URL, signed when the file lives on your authenticated server. */
    url: string | undefined;
}
export type FileOpeners = Partial<Record<OfficeKind, (detail: OpenFileDetail) => void>>;
type RailView = 'activity' | 'chat' | 'teams' | 'calendar' | 'calls' | 'files' | 'followed' | 'drafts';
type Panel = '' | 'chat' | 'people';
export declare class TeamsApp extends TeamsLitElement {
    static styles: import("lit").CSSResult[];
    static properties: {
        workspaceId: {
            type: StringConstructor;
            attribute: string;
        };
        userName: {
            type: StringConstructor;
            attribute: string;
        };
        userId: {
            type: StringConstructor;
            attribute: string;
        };
        serverConfig: {
            type: StringConstructor;
            attribute: string;
        };
        config: {
            attribute: boolean;
        };
        uploadFile: {
            attribute: boolean;
        };
        openers: {
            attribute: boolean;
        };
        embeds: {
            attribute: boolean;
        };
        preview: {
            state: boolean;
        };
        addingTab: {
            state: boolean;
        };
        creatingChannel: {
            state: boolean;
        };
        newChat: {
            state: boolean;
        };
        chatPeople: {
            state: boolean;
        };
        meetingForm: {
            state: boolean;
        };
        meetingDetails: {
            state: boolean;
        };
        rail: {
            state: boolean;
        };
        tab: {
            state: boolean;
        };
        focusedChannelTab: {
            state: boolean;
        };
        panel: {
            state: boolean;
        };
        meeting: {
            state: boolean;
        };
        settingsOpen: {
            state: boolean;
        };
        mobileView: {
            state: boolean;
        };
        toast: {
            state: boolean;
        };
        activityToasts: {
            state: boolean;
        };
        activityFilter: {
            state: boolean;
        };
        highlightId: {
            state: boolean;
        };
        identity: {
            state: boolean;
        };
        followedUnreadOnly: {
            state: boolean;
        };
        theme: {
            state: boolean;
        };
        fileOpenPreference: {
            state: boolean;
        };
        chatDensity: {
            state: boolean;
        };
        showAppNames: {
            state: boolean;
        };
        authRevision: {
            state: boolean;
        };
    };
    workspaceId: string;
    userName: string;
    userId: string;
    serverConfig: string;
    /** Server settings. Omit to use the settings dialog (remembered in this browser) or local mode. */
    config: TeamsServerConfig | null;
    /** Where attachments go. Default: your server's `/files` endpoint. */
    uploadFile: FileUploader | undefined;
    /** Per-product openers override the built-in preview. */
    openers: FileOpeners;
    /** Host embedding pages, for example a PowerPoint viewer accepting a file URL. */
    embeds: FileEmbeds;
    preview: OpenFileDetail | null;
    rail: RailView;
    tab: string;
    private focusedChannelTab;
    addingTab: boolean;
    creatingChannel: boolean;
    newChat: boolean;
    chatPeople: boolean;
    /** The New / Edit meeting form: the meeting being edited, the prefilled start and, when only one
     * occurrence of a repeating meeting is edited, its original start. */
    meetingForm: {
        meetingId: string;
        start: number;
        occurrence?: number;
    } | null;
    /** The meeting details dialog: the meeting and the occurrence that was opened. */
    meetingDetails: {
        meetingId: string;
        start: number;
        recurrenceId?: number;
    } | null;
    panel: Panel;
    meeting: boolean;
    settingsOpen: boolean;
    /** Compact shell only: the channel list or the conversation (and other content). */
    mobileView: 'list' | 'conversation';
    toast: string;
    /** The newest activity item announced while the tab is visible. */
    activityToasts: ActivityItem[];
    activityFilter: ActivityFilter;
    /** A message briefly highlighted after opening it from Activity or the pinned bar. */
    highlightId: string;
    identity: Identity | null;
    followedUnreadOnly: boolean;
    theme: TeamsTheme;
    fileOpenPreference: 'teams' | 'browser';
    chatDensity: 'comfy' | 'compact';
    showAppNames: boolean;
    /** Bumped when the sign-in state changes, so the client restarts with or without a session. */
    authRevision: number;
    /** Sign-in for servers that require accounts; a server without them never gates the app. */
    private readonly signIn;
    private authKey;
    private readonly teams;
    /** `disconnect()` was called: no client runs until `connect()`. */
    private offline;
    private toastTimer;
    private readonly activityToastTimers;
    private highlightTimer;
    private stopActivity;
    private openRequest;
    /** The channel last open in the Teams app, restored when you come back from Chat. */
    private lastChannelId;
    private retainedTab;
    private themeStorageKey;
    private readonly popoutRequested;
    private readonly popout;
    constructor();
    /** The core client behind this element, for hosts that want the raw actions. */
    get client(): TeamsClient | null;
    /** The state the element shows, or `null` while no client runs. */
    getState(): TeamsState | null;
    /**
     * Calls `listener` after every state change and whenever the client is replaced or stopped, for
     * the life of the element: one subscription follows every client it creates.
     */
    subscribeState(listener: () => void): () => void;
    /** Starts the client again (after `disconnect()`, or to reconnect now). */
    connect(): void;
    /** Stops the client and keeps it stopped until `connect()`; the workspace stays on screen. */
    disconnect(): void;
    /** Opens a channel or chat as if it was clicked. `false` when an unsaved preview kept it. */
    openChannel(channelId: string): boolean;
    /** Opens the call (pre-join first) of a channel or chat; default the selected one. */
    startCall(channelId?: string): void;
    /** Moves the keyboard to the message box, or to the app bar when there is none. */
    focusWorkspace(): boolean;
    connectedCallback(): void;
    private resolveConfig;
    protected willUpdate(changed: PropertyValues<this>): void;
    protected updated(): void;
    /** Add a Tab is opened rarely, so its dialog loads then; the element upgrades in place, open. */
    private loadAddTabDialog;
    private notify;
    /** Deliver a notification the core allowed: a toast in a visible tab, else a desktop one. */
    private announce;
    private openFile;
    /** Preview a host-provided website or file without changing shared conversation state. */
    previewContent(detail: OpenFileDetail): void;
    /** Context for the in-app confirm and prompt dialogs; they mount inside the app's theme. */
    private get dialogs();
    private canLeaveContent;
    /**
     * Close the content preview. When it holds unsaved edits the user is asked in a dialog and this
     * returns false; if they discard, `retry` (the navigation that was held back) runs.
     */
    private closePreview;
    private closeMainPreview;
    disconnectedCallback(): void;
    private createChannel;
    private commitChannel;
    private focusChannelHeading;
    private onCallAction;
    private applySettings;
    private selectRail;
    private startMeeting;
    private selectChannel;
    private backToConversationList;
    private askSettings;
    private closeSettings;
    /**
     * The theme a host asks for (the `theme` prop of the bindings): it wins over the one the person
     * saved, and `undefined` gives that one back. While it is set, a choice in the settings dialog
     * still shows and is saved, until the host sets another theme.
     */
    setHostTheme(theme: 'light' | 'dark' | 'auto' | undefined): void;
    private savedTheme;
    private applyTheme;
    /** Which screen the compact shell shows: the channel or call list, or the content itself. */
    private mobileScreen;
    private handleActivityShortcut;
    private focusMessageSearch;
    private focusComposer;
    protected render(): import("lit").TemplateResult<1>;
    private signInScreen;
    private welcome;
    /** A workspace written by a newer release is read-only here: say why instead of failing quietly. */
    private isLocked;
    private schemaBanner;
    private searchKey;
    private topbar;
    private dismissToast;
    private activityToastView;
    private sidebar;
    private main;
    private conversation;
    private channelTabKey;
    private channelTabBlur;
    private selectTab;
    private openSearchHit;
    /** Scroll a message into view and highlight it, opening its thread when needed. */
    private revealMessage;
    /** Open an Activity item: its channel or thread, scrolled to the message, and mark it read. */
    private openActivity;
    private openThread;
    private callHeading;
    /** Teams rail: if a chat is selected, go back to the channel you were in. */
    private leaveChatSelection;
    private chatEmpty;
    private commitChat;
    private chatDialogs;
    private calendarMain;
    /** Open the calendar on a meeting's details, for example from its reminder. */
    private openMeeting;
    private joinMeeting;
    private saveMeeting;
    private calendarDialogs;
    private resumeDraft;
    private closeThread;
    private pinFile;
    private saveCopyFor;
    private fileList;
    private allFiles;
    private meetingView;
}
export declare const defineTeamsApp: import("../../index.js").Definer;
