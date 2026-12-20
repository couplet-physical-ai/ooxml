import type { TimelineStep } from './animation-timeline-types.js';
/** Whether two sibling behaviours can safely share one CSS animation list. */
export declare function canComposeParallelSteps(left: TimelineStep, right: TimelineStep): boolean;
/** Compose independent CSS properties without dropping either behaviour. */
export declare function composeParallelSteps(left: TimelineStep, right: TimelineStep): TimelineStep;
/** Properties ("transform" / "opacity" / "color" / "filter" / "unknown") a keyframe animates. */
export declare function keyframeAnimatedProperties(keyframeName: string): Set<string>;
//# sourceMappingURL=animation-parallel-composition.d.ts.map