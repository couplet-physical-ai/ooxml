/** Accessible Font/Advanced tabs, with roving keyboard focus. */
export declare function createFontDialogTabs(): {
    list: HTMLDivElement;
    basic: HTMLDivElement;
    advanced: HTMLDivElement;
    reset: () => void;
    showAdvanced: () => void;
};
