/**
 * Cached DOM view of a ribbon's controls/stacks/groups/panels so repeated refreshes skip
 * `querySelectorAll` walks and DOM writes whenever `isHidden` results have not changed.
 */
export declare class RibbonVisibilityCache {
    #private;
    constructor(root: HTMLElement);
    invalidate(): void;
    apply(isHidden: (id: string) => boolean): void;
}
export declare function applyRibbonVisibility(root: HTMLElement, isHidden: (id: string) => boolean): void;
