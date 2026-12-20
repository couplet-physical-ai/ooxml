/** Where a viewer may take a deck's sounds from, read when a sound plays. */
export interface DeckSoundSources {
    /** The viewer's archive path to blob URL map, filled by its load pipeline. */
    readonly mediaUrls?: ReadonlyMap<string, string> | undefined;
    /** Whether this viewer allows the deck's linked content now. */
    readonly linkedContent: boolean;
}
/**
 * Sources for a sound that is not the deck's: the Sound pickers' built-in sounds
 * (data URLs). Nothing linked plays through it.
 */
export declare const BUILT_IN_SOUNDS: DeckSoundSources;
/** How {@link playDeckSound} plays a sound. */
export interface PlayDeckSoundOptions {
    /** Repeat until stopped or replaced ("Loop Until Next Sound"). */
    readonly loop?: boolean;
    /** Play alongside the current sound instead of replacing it (a hyperlink's sound). */
    readonly overlap?: boolean;
}
/**
 * The address the browser may play for `source`: a data or blob URL as it is,
 * an archive path through `mediaUrls`, and a web address only when
 * `linkedContent` allows it. `undefined` when there is nothing it may play.
 */
export declare function resolveDeckSound(source: string | undefined, sources: DeckSoundSources): string | undefined;
/**
 * Play the deck sound `source` names, as {@link resolveDeckSound} allows it.
 * Silently ignores a sound it may not play, autoplay refusals and runtimes
 * without audio.
 */
export declare function playDeckSound(source: string | undefined, sources: DeckSoundSources, options?: PlayDeckSoundOptions): void;
/** Stop the sound {@link playDeckSound} last started without `overlap`, if any. */
export declare function stopDeckSound(): void;
//# sourceMappingURL=deck-sound.d.ts.map