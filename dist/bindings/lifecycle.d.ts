/** The standard callback names, in documentation order. */
export declare const LIFECYCLE_SLOTS: readonly ['onReady', 'onLoad', 'onError', 'onDirtyChange', 'onModeChange', 'onZoomChange', 'onSelectionChange'];
export type LifecycleSlot = (typeof LIFECYCLE_SLOTS)[number];
/** One slot: the element event that fires it, and the callback's arguments (default the detail). */
export interface LifecycleRule {
    readonly event: string;
    readonly args?: (event: CustomEvent) => readonly unknown[];
}
/**
 * Slot to event name or rule. `onReady: 'mount'` means the binding itself calls `onReady(handle)`
 * once the element is mounted (the element has no ready event).
 */
export type LifecycleMap = {
    readonly [K in LifecycleSlot]?: string | LifecycleRule;
};
interface WithLifecycle {
    readonly events: Readonly<Record<string, {
        readonly option: string;
    }>>;
    readonly lifecycle?: LifecycleMap;
}
/** The slot rules to listen for: those the contract maps to an event and its events do not
 * already deliver under the same option name. */
export declare function lifecycleRules(contract: WithLifecycle): [LifecycleSlot, LifecycleRule][];
/** The slots a contract adds as handler options (every mapped slot its events do not name). */
export declare function lifecycleOptionNames(contract: WithLifecycle): LifecycleSlot[];
/** Vue emit and Angular output name of a slot: `onDirtyChange` is `dirtyChange`. */
export declare const lifecycleEmitName: (slot: string) => string;
export {};
