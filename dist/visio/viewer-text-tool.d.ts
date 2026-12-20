import type { ViewerController, ViewerState } from './controller.js';
/** Fixed-size plain-text boxes. Native automatic sizing and rich content editing are separate. */
export declare class ViewerTextTool {
    #private;
    private readonly viewport;
    private readonly controller;
    private readonly options;
    constructor(viewport: HTMLElement, controller: ViewerController, options: {
        active(): boolean;
        announce(message: string): void;
        revealEdit(): void;
    });
    get drafting(): boolean;
    wire(): () => void;
    render(state: ViewerState): void;
    cancel(): void;
}
