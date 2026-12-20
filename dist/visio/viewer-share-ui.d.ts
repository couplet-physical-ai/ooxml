import { type ShareDialogController } from '../dialog/share-controller.js';
import type { OfficeProfile } from '../controls.js';
import { type OfficeUiRibbonActions } from '../ribbon/ribbon-actions.js';
import type { ViewerShare } from './viewer-share.js';
export interface VisioShareUiSetup {
    element: HTMLElement;
    root: ShadowRoot;
    /** The `office-ui-ribbon`; Share goes in its `actions` slot, as in Word and Excel. */
    ribbon: HTMLElement;
    share: ViewerShare;
    profile(): OfficeProfile;
    locale(): string;
}
export interface VisioShareUi {
    readonly dialog: ShareDialogController;
    readonly actions: OfficeUiRibbonActions;
    /** The Share command: announced as `file-command`, then the Share dialog unless a host took it. */
    share(): void;
    refresh(): void;
    relocalize(): void;
    destroy(): void;
}
/**
 * Visio's Share button (the tab row's `office-ui-ribbon-actions`, Share only) and the shared Share
 * dialog, wired to the viewer's session. File > Share > Share with people runs the same command.
 */
export declare function attachVisioShare(setup: VisioShareUiSetup): VisioShareUi;
