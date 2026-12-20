export interface RecoveryOffer {
    name: string;
    savedAt: number;
    restore(): Promise<void>;
    discard(): Promise<void>;
}
type Dialog = HTMLElement & {
    open: boolean;
    show(): void;
    close(): void;
};
/**
 * "Recover Drawing": shown when a file is opened that has a kept AutoRecover copy. The file name
 * and time are user data and go in as text only. Restore opens the kept copy; Discard deletes it;
 * closing the dialog keeps it for next time.
 */
export declare class RecoverDialog {
    #private;
    /** Told what was done, for the status line. */
    private readonly done;
    private readonly locale;
    private readonly translate;
    private readonly heading;
    private readonly restored;
    readonly dialog: Dialog;
    constructor(root: ShadowRoot, 
    /** Told what was done, for the status line. */
    done: (message: string, failed?: boolean) => void, locale?: () => string | undefined, translate?: (text: string) => string, heading?: string, restored?: string);
    show(offer: RecoveryOffer): void;
    close(): void;
}
export {};
