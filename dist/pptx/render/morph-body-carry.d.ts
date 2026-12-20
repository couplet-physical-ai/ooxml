import type { MorphTextPiecePlan } from './morph-text-piece-plan.js';
import type { MorphPair } from './morph-types.js';
/**
 * Add the carry of every split pair's body copies to the piece plan that
 * already animates them, and their outline tracks to `outlineAnimations`.
 */
export declare function addMorphBodyCopyCarry(pairs: readonly MorphPair[], durationMs: number, pieces: MorphTextPiecePlan, outlineAnimations: Map<string, string>, customGeometryAnimations?: Map<string, string>, outlineStrandAnimations?: Map<string, string[]>): void;
//# sourceMappingURL=morph-body-carry.d.ts.map