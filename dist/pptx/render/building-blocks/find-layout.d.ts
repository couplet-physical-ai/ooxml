/**
 * Find / Replace and Layout apply / reset as the building blocks expose them, over a small port
 * each binding implements with its own find bar state and layout switching. DOM-free and
 * framework-free.
 *
 * @module render/building-blocks/find-layout
 */
import type { PptxLayoutOption, PptxSlide } from 'ooxml-core/pptx';
import type { BuildingBlockResult } from '../building-block-actions.js';
import type { FindResult } from '../find-replace.js';
import type { FindReplaceOptions } from '../find-replace-session.js';
import type { BuildingBlockFindReplace, BuildingBlockLayoutActions } from './actions-types.js';
/** A binding's find bar: its current values and the operations behind them. */
export interface BuildingBlockFindReplacePort {
    open: boolean;
    setOpen(open: boolean): void;
    query: string;
    replacement: string;
    options: FindReplaceOptions;
    matches: readonly FindResult[];
    currentIndex: number;
    setQuery(query: string): void;
    setReplacement(replacement: string): void;
    setOptions(change: Partial<FindReplaceOptions>): void;
    find(): void;
    /** Go to the match `delta` (1 or -1) away, wrapping around. */
    navigate(delta: 1 | -1): void;
    replaceCurrent(): void;
    replaceAll(): void;
}
/** Refuses an action (the failure to return) or lets it run (undefined). */
export type RefuseReplace = () => BuildingBlockResult | undefined;
/** Find / Replace as the building blocks expose it. */
export declare function buildFindReplaceActions(port: BuildingBlockFindReplacePort, refuseReplace: RefuseReplace): BuildingBlockFindReplace;
export interface LayoutActionDeps {
    activeSlide: PptxSlide | undefined;
    scopedLayouts: PptxLayoutOption[];
    /** Read at call time: the latest layouts the active slide may switch to. */
    getScopedLayouts: () => PptxLayoutOption[];
    getActiveSlide: () => PptxSlide | undefined;
    refuse: (id: 'applyLayout' | 'resetLayout') => BuildingBlockResult | undefined;
    applyLayout: (path: string) => Promise<void>;
}
/** Layout apply / reset with the slide master's layouts as the allowed set. */
export declare function buildLayoutActions(deps: LayoutActionDeps): {
    layout: BuildingBlockLayoutActions;
    apply: (path: string, requireListed: boolean) => Promise<BuildingBlockResult>;
    reset: () => Promise<BuildingBlockResult>;
};
//# sourceMappingURL=find-layout.d.ts.map