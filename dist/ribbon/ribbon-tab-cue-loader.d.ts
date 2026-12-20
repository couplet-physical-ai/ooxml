type CueModule = Pick<typeof import('./ribbon-tab-cue.js'), 'wireRibbonTabCue'>;
/**
 * Loads the tab-strip overflow cue (`ribbon-tab-cue.ts`) on demand for a ribbon with an
 * `overflow-label`. A failed chunk load is not final: the next `ensure()`, which the ribbon calls
 * on every update, tries again.
 */
export declare class RibbonTabCueLoader {
    private controller;
    private readonly ribbon;
    private readonly load;
    constructor(ribbon: HTMLElement, load?: () => Promise<CueModule>);
    ensure(): void;
    stop(): void;
}
export {};
