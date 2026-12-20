/** Encode float samples as 16-bit PCM, interleaving both channels for a stereo recording. */
export declare function encodeWav(samples: Float32Array, sampleRate?: number, right?: Float32Array): Uint8Array;
/**
 * Encode bytes as base64 without `Buffer`/`btoa`, for portability across
 * browser bindings and `packages/core`'s Node-based Vitest environment.
 */
export declare function bytesToBase64(bytes: Uint8Array): string;
/** Wrap WAV bytes in a `data:audio/wav;base64,...` URL. */
export declare function wavDataUrl(bytes: Uint8Array): string;
//# sourceMappingURL=effect-sound-wav-encoder.d.ts.map