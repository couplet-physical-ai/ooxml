export declare function isSelectionSet(name: string): boolean;
export declare function addInCapabilities(hasSelection: boolean): {
    sets: Map<string, string>;
} | {
    sets?: never;
};
export declare function isAddInSetSupported(hasSelection: boolean, name: string, minVersion?: string): boolean;
