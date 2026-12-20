/**
 * slide-transition-sound: the decision logic behind the ribbon's Transitions >
 * Sound picker.
 *
 * WHY shared: every binding's Sound `<select>` used to render permanently
 * `disabled` with a single "[No Sound]" entry and a comment explaining there
 * was nothing behind it to author. Picking a NEW sound is a two-part problem -
 * what the picker should show (its options and the currently-selected value)
 * and what a pick writes onto the transition - and both parts are pure: no
 * framework is needed to decide either. Only reading the chosen `File`'s bytes
 * (a `FileReader`/`<input type="file">` concern) stays in each binding.
 *
 * A newly-picked file has no relationship id yet (it is not embedded in the
 * package), so it is carried on `PptxSlideTransition.soundData` as a `data:`
 * URL, mirroring how `imageData`/`mediaData` carry an unembedded picture or
 * media file until the save pipeline writes it into the package and mints a
 * relationship (`packages/core`'s `embedTransitionSound`, invoked from the
 * slide save writer). Once that happens `soundRId`/`soundPath` are populated
 * and `soundData` is cleared, exactly like `imagePath` for a picture.
 *
 * WHY the stock gallery needed no core changes: `PptxSlideTransition.soundName`
 * and its write side (`slide-transition-xml.ts`'s `buildTransitionSound`)
 * already round-trip an OOXML `@_name`, which is exactly what COM-verified
 * ground truth (PowerPoint 2016, `SlideShowTransition.SoundEffect.
 * ImportFromFile`, 2026-09-06) showed PowerPoint itself writes for a stock
 * sound: `<p:snd r:embed="rIdN" name="APPLAUSE.WAV"/>`, no separate
 * "built-in" flag anywhere. {@link applyTransitionStockSound} only needed to
 * add an AUTHORING path that stages one of `effect-sound-catalogue.ts`'s 19
 * synthesised sounds with its canonical name.
 *
 * @module render/slide-transition-sound
 */
import type { PptxSlideTransition } from 'ooxml-core/pptx';
/** A local sound file the user picked, already read into memory. */
export interface TransitionSoundFilePick {
    /** The file's original name, e.g. "chime.wav". Shown in the picker and
     * stored as `soundFileName` for display until the deck is reloaded. */
    name: string;
    /** The file's bytes as a `data:` URL, ready for the save pipeline to embed. */
    dataUrl: string;
}
/** Value the picker's "no transition sound" entry commits. */
export declare const TRANSITION_SOUND_NONE_VALUE = "none";
/** Value the picker's "browse for a sound file" entry commits. */
export declare const TRANSITION_SOUND_OTHER_VALUE = "other";
/** Value shown for the sound the slide currently carries, once one is set. */
export declare const TRANSITION_SOUND_CURRENT_VALUE = "current";
/** One entry of the Sound `<select>`. */
export interface TransitionSoundOption {
    value: string;
    /** i18n key for a built-in label (None / Other Sound...). Absent for the
     * currently-picked file, whose name is shown untranslated. */
    i18nKey?: string;
    /** Literal label text, used instead of `i18nKey` for the picked file's name. */
    label?: string;
}
/**
 * Options for the Sound `<select>`, in the order PowerPoint's own Sound
 * dropdown uses: the file already picked (if any, and not a stock match),
 * then None, then PowerPoint's 19 built-in stock sounds, then the browse
 * entry.
 */
export declare function transitionSoundOptions(transition: PptxSlideTransition | undefined): TransitionSoundOption[];
/** The value the Sound `<select>` should currently show as selected. */
export declare function transitionSoundSelectedValue(transition: PptxSlideTransition | undefined): string;
/**
 * The transition fields a newly-picked local sound file writes.
 *
 * Clears `soundRId`/`soundPath` (any previous embedded sound's identity) and
 * `stopSound` (a fresh sound cannot also be "stop the current sound"), so the
 * save pipeline's `buildTransitionSound` treats `soundData` as authoritative
 * until it is embedded.
 */
export declare function applyTransitionSoundFile(file: TransitionSoundFilePick): Partial<PptxSlideTransition>;
/**
 * The transition fields a stock gallery pick (`catalogueId`, e.g. `"chime"`)
 * writes: the synthesised sound staged pending, with the catalogue's
 * canonical `@_name` so PowerPoint recognises it as that built-in sound on
 * reload (see the module doc comment). Returns `undefined` for an id absent
 * from the catalogue.
 */
export declare function applyTransitionStockSound(catalogueId: string): Partial<PptxSlideTransition> | undefined;
/**
 * The stock-gallery id matching `transition`'s current sound, when its
 * `soundName` names one of PowerPoint's 19 built-in sounds. `undefined` for a
 * custom sound file or no sound at all.
 */
export declare function transitionStockSoundId(transition: PptxSlideTransition | undefined): string | undefined;
/** The transition fields the picker's "None" entry writes: no sound at all. */
export declare function clearTransitionSound(): Partial<PptxSlideTransition>;
/**
 * Read a locally-picked sound file into a `data:` URL, ready for
 * {@link applyTransitionSoundFile}.
 *
 * `FileReader` is a DOM API every binding already has, but all five Sound
 * pickers were hand-rolling the identical `onload`/`onerror` plumbing around
 * it; wrapping it once here is what {@link applyTransitionSoundFile} already
 * does for the field mapping. Resolves `null` (never rejects) on a read
 * failure, so a caller can skip the commit instead of needing a try/catch.
 */
export declare function readSoundFileAsDataUrl(file: File): Promise<string | null>;
//# sourceMappingURL=slide-transition-sound.d.ts.map