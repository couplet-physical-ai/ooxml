import type { PptxNativeAnimation } from 'ooxml-core/pptx';
/** Paint a held native visibility flip at its child offset, without interpolated opacity. */
export declare function buildVisibilitySetKeyframe(anim: PptxNativeAnimation, uid: number): {
    keyframeName: string;
    css: string;
    easing: string;
} | undefined;
//# sourceMappingURL=animation-visibility-keyframe.d.ts.map