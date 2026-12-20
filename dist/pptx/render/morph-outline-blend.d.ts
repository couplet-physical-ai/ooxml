import type { SvgPathCommand } from './morph-types.js';
/**
 * Two outlines as two rings of the same length whose points correspond, or
 * `undefined` when either is not one closed sub-path.
 */
export declare function blendOutlineCommands(a: readonly SvgPathCommand[], b: readonly SvgPathCommand[]): [SvgPathCommand[], SvgPathCommand[]] | undefined;
//# sourceMappingURL=morph-outline-blend.d.ts.map