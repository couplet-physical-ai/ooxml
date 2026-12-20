import type { ShadowLayer } from './morph-effect-shadow.js';
/** `box-shadow` layers, `[]` for none, or `undefined` when a layer cannot be read. */
export declare function parseShadows(value: string | undefined): ShadowLayer[] | undefined;
/** A layer's lengths scaled into a frame `kx` x `ky` times the one it was written in. */
export declare function scaleLayer(layer: ShadowLayer, kx: number, ky: number): ShadowLayer;
/** The same layer in another colour alpha. */
export declare function withAlpha(layer: ShadowLayer, alpha: number): ShadowLayer;
/** `drop-shadow()` functions of a filter, or `undefined` when it has anything else. */
export declare function parseDropShadows(value: string | undefined): ShadowLayer[] | undefined;
//# sourceMappingURL=morph-effect-parse.d.ts.map