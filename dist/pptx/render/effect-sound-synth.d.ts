/** A synthesised stock sound, ready to embed or play. */
export interface EffectSoundAsset {
    /** Catalogue id, e.g. `"chime"`. */
    id: string;
    /** The canonical PowerPoint file name (also the OOXML `@_name` to write). */
    fileName: string;
    /** Raw 16-bit mono WAV bytes. */
    bytes: Uint8Array;
    /** `data:audio/wav;base64,...` form of {@link bytes}, ready for playback or staging as a pending embed. */
    dataUrl: string;
}
/**
 * Synthesise (or return the cached synthesis of) the stock sound named by
 * `id`. Returns `undefined` for an id absent from the catalogue.
 */
export declare function getEffectSoundAsset(id: string): EffectSoundAsset | undefined;
//# sourceMappingURL=effect-sound-synth.d.ts.map