import type { ViewerController, ViewerState } from './controller.js';
import { type FindBar } from './viewer-search.js';
/** Literal occurrence draft. Controller tokens retain scope through owned result navigation. */
export declare class ViewerReplace {
    #private;
    private readonly bar;
    private readonly controller;
    private readonly announce;
    constructor(bar: FindBar, controller: ViewerController, announce: (message: string) => void);
    wire(): () => void;
    showReplace(): void;
    showFind(): void;
    render(state: ViewerState): void;
}
