import type { ViewerController, ViewerState } from './controller.js';
import type { VisioPageSetupTab } from './page-setup-action.js';
/**
 * Visio's Page Setup dialog (Design > Page Setup launcher, File > Print > Page Setup). OK commits
 * one page transaction; Size to fit drawing contents follows as a second step because it also
 * moves shapes. The core refuses formulas and locks it cannot prove.
 */
export declare class ViewerPageSetupDialog {
    #private;
    private readonly controller;
    private readonly announce;
    constructor(root: ShadowRoot, controller: ViewerController, announce?: (message: string) => void);
    get element(): HTMLElement;
    show(tab?: VisioPageSetupTab): void;
    close(): void;
    render(state: ViewerState): void;
}
