import type { ChainedMotionAnimation } from './animation-motion-path-chain.js';
import type { AnimationElementBox } from './animation-render-context.js';
import type { TransformKeyframePrefixes } from './animation-transform-keyframes.js';
/**
 * Build one `@keyframes` block covering a whole chained journey. Waypoints
 * land at their authored TIME positions: each segment keeps its own duration
 * and accel/decel easing, and a gap between segments holds the last reached
 * position via duplicated keyframes. Duplicate progress values (segment
 * joints whose endpoints disagree slightly) resolve by last-wins, matching
 * CSS's own duplicate-keyframe rule.
 */
export declare function buildChainedMotionKeyframes(anim: ChainedMotionAnimation, uid: number, prefixes: TransformKeyframePrefixes, box?: AnimationElementBox): {
    keyframeName: string;
    css: string;
} | undefined;
//# sourceMappingURL=animation-motion-chain-keyframes.d.ts.map