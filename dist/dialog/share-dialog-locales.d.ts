/**
 * The shared Share dialog's captions in each display locale the products ship (English, French,
 * German, Spanish, Simplified Chinese), so Word, Excel and Visio need no dictionary entries of
 * their own for it. Pure data; `{count}` is replaced by the number of people.
 */
export interface OfficeShareDialogLabels {
    title: string;
    activeTitle: string;
    description: string;
    createTab: string;
    joinTab: string;
    roomName: string;
    yourName: string;
    serverUrl: string;
    serverPlaceholder: string;
    serverHint: string;
    invitation: string;
    invitationPlaceholder: string;
    start: string;
    join: string;
    cancel: string;
    close: string;
    stop: string;
    link: string;
    copy: string;
    copied: string;
    linkHint: string;
    session: string;
    server: string;
    noServer: string;
    people: string;
    you: string;
    peopleCount: string;
    invalidRoom: string;
    /** A peer-to-peer invitation link without its session key, which cannot be joined. */
    missingKey: string;
    statusOff: string;
    statusConnecting: string;
    statusConnected: string;
    statusJoining: string;
    statusDisconnected: string;
    statusError: string;
}
export declare const SHARE_DIALOG_LOCALES: readonly ['en', 'fr', 'de', 'es', 'zh-CN'];
export type ShareDialogLocale = (typeof SHARE_DIALOG_LOCALES)[number];
/** Captions per locale. */
export declare const SHARE_DIALOG_LABELS: Readonly<Record<ShareDialogLocale, Readonly<OfficeShareDialogLabels>>>;
/** The captions for a product locale (`fr-CA` uses French), English when it is not shipped. */
export declare function shareDialogLabels(locale: string | undefined): OfficeShareDialogLabels;
