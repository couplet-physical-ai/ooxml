/**
 * Pure, deterministic PCM synthesis primitives for the stock effect-sound
 * gallery (see `effect-sound-catalogue.ts` / `effect-sound-generators.ts`).
 *
 * Every helper is a function of its numeric parameters only: no DOM API, no
 * `Math.random()`. `noiseAt` replaces `Math.random()` with a deterministic
 * hash-of-index generator so a noise-based sound (applause, drum roll, ...)
 * synthesises byte-for-byte identical samples on every run, which is what
 * `effect-sound-synth.test.ts` asserts.
 *
 * @module render/effect-sound-dsp
 */
/** Sample rate every stock sound is synthesised at (22.05 kHz mono). */
export declare const SAMPLE_RATE = 22050;
/** Number of samples spanning `durationSec` at {@link SAMPLE_RATE}. */
export declare function samplesFor(durationSec: number): number;
/** `durationSec` of silence. */
export declare function silence(durationSec: number): Float32Array;
/** Deterministic white noise, `seed` selecting a distinct sequence. */
export declare function whiteNoise(durationSec: number, seed?: number): Float32Array;
/** One-pole low-pass filter; smaller `alpha` means heavier smoothing. */
export declare function lowpass(input: Float32Array, alpha: number): Float32Array;
/** A pure sine tone at `freqHz` for `durationSec`. */
export declare function sineTone(freqHz: number, durationSec: number, phase?: number): Float32Array;
/** A linear frequency sweep (chirp) from `freqStartHz` to `freqEndHz`. */
export declare function sweepTone(freqStartHz: number, freqEndHz: number, durationSec: number): Float32Array;
/** Exponential decay envelope: 1 at sample 0, decaying toward 0. */
export declare function decayEnvelope(n: number, decayRate: number): Float32Array;
/** Linear attack/decay envelope: 0 -> 1 over `attackSec`, then 1 -> 0. */
export declare function adEnvelope(n: number, attackSec: number): Float32Array;
/** Element-wise multiply, truncated to the shorter input. */
export declare function multiply(a: Float32Array, b: Float32Array): Float32Array;
/** Uniform gain. */
export declare function scale(a: Float32Array, gain: number): Float32Array;
/** Sum multiple buffers (mixing), sized to the longest input. */
export declare function add(...arrays: Float32Array[]): Float32Array;
/** Sequence buffers end-to-end (splicing, not mixing). */
export declare function concat(...arrays: Float32Array[]): Float32Array;
/** Scale so the loudest sample hits `peak` (default 0.9, leaving headroom). */
export declare function normalize(samples: Float32Array, peak?: number): Float32Array;
//# sourceMappingURL=effect-sound-dsp.d.ts.map