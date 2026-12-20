import type { EditorLocale } from './localization.js';
import type { RibbonAction } from './ribbon-action.js';
import type { SmartArtController, SmartArtHost } from './smartart-controller.js';
/** The "Choose a SmartArt Graphic" dialog frame; the picker goes in once the UI has loaded. */
export declare const createSmartArtDialogShell: () => HTMLElement;
export declare class SmartArtSlot {
    private readonly host;
    /** The text pane: an `<office-ui-smartart-text-pane>` the controller defines and adopts. */
    readonly pane: HTMLElement;
    readonly dialog: {
        readonly element: HTMLElement;
    };
    private controller;
    private loading;
    private locale;
    constructor(host: SmartArtHost);
    get textPaneOpen(): boolean;
    /** Loads the SmartArt UI and its controller once. */
    load(): Promise<SmartArtController>;
    /** Handles the SmartArt actions (loading the UI on the first one); false for everything else. */
    handle(action: RibbonAction): boolean;
    /** Shows the text pane for the selected diagram while it is open. */
    sync(): void;
    setLocale(locale: EditorLocale): void;
    /** A new document: no current node, and the text pane closed. */
    reset(): void;
}
