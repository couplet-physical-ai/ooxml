/** Builds and updates Draw groups, commands and their accessible availability reasons. */
export declare function createDrawRibbonControls(doc: Document, t: (key: string) => string): {
    groups: HTMLElement[];
    group: (id: string, key: string) => HTMLDivElement;
    button: (parent: HTMLElement, id: string, key: string, reason: () => string, action: () => void) => HTMLButtonElement;
    sync: (customText?: HTMLElement) => void;
};
//# sourceMappingURL=draw-ribbon-controls.d.ts.map