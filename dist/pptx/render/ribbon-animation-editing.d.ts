import { type PptxAnimationTimelineAnchor, type PptxAnimationDirection, type PptxElementAnimation, type PptxElement, type PptxNativeAnimation, type PptxSlide } from 'ooxml-core/pptx';
export interface AnimationEditingSlide {
    id?: string | undefined;
    elements?: readonly PptxElement[] | undefined;
    animations?: readonly PptxElementAnimation[] | undefined;
    animationTimelineAnchors?: readonly PptxAnimationTimelineAnchor[] | undefined;
    nativeAnimations?: readonly PptxNativeAnimation[] | undefined;
    rawTiming?: PptxSlide['rawTiming'];
}
export type CommitRibbonAnimations = (animations: PptxElementAnimation[], timing?: Pick<PptxSlide, 'rawTiming' | 'nativeAnimations'>) => void;
export interface RibbonAnimationEditing {
    slide: AnimationEditingSlide | undefined;
    elementId: string | undefined;
    commit: CommitRibbonAnimations | undefined;
    nativeEffectId?: number | undefined;
}
export declare const RIBBON_ANIMATION_START_MODES: readonly ['onClick', 'withPrevious', 'afterPrevious'];
type StartMode = (typeof RIBBON_ANIMATION_START_MODES)[number];
export type RibbonAnimationTimingEdit = {
    field: 'start';
    value: StartMode;
} | {
    field: 'duration' | 'delay';
    value: number;
} | {
    field: 'direction';
    value: PptxAnimationDirection;
} | {
    field: 'move';
    value: -1 | 1;
};
export declare function isRibbonAnimationStart(value: string): value is StartMode;
export declare function nativeRibbonTimingTarget(editing: RibbonAnimationEditing | undefined): PptxNativeAnimation | undefined;
export declare function ribbonAnimationTiming(editing: RibbonAnimationEditing | undefined): {
    start: "afterPrevious" | "onClick" | "onHover" | "onMediaBookmark" | "onShapeClick" | "withPrevious";
    durationMs: number;
    delayMs: number;
    earlier: boolean;
    later: boolean;
    startOptions: ("afterPrevious" | "onClick" | "withPrevious")[];
    startRefusal: import("ooxml-core/pptx").NativeAnimationStartRefusal | undefined;
} | {
    start: "afterPrevious" | "onClick" | "onHover" | "onMediaBookmark" | "onShapeClick" | "withPrevious";
    durationMs: number;
    delayMs: number;
    earlier: boolean;
    later: boolean;
    startOptions: readonly ["onClick", "withPrevious", "afterPrevious"];
    startRefusal: undefined;
} | undefined;
/** Route ribbon edits through the same operations as the Animation Pane. */
export declare function editRibbonAnimationTiming(editing: RibbonAnimationEditing | undefined, edit: RibbonAnimationTimingEdit): 'stale' | void;
export {};
//# sourceMappingURL=ribbon-animation-editing.d.ts.map