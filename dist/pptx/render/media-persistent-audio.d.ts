/**
 * Persistent audio manager: keeps "play across slides" audio alive when the
 * presentation advances and its source slide unmounts.
 *
 * Framework-agnostic (document-level, no framework types): every binding
 * registers its cross-slide audio here instead of letting the element die
 * with the slide DOM. Registered audio lives hidden on `document.body` until
 * {@link stopAllPersistentAudio} tears it down on presentation exit.
 */
/** Whether an element's audio is already registered (and thus playing). */
export declare function hasPersistentAudio(elementId: string): boolean;
/**
 * Register (and start) a cross-slide audio track. Idempotent per element id:
 * re-registering while the track is alive is a no-op, so re-entering the
 * slide that owns the audio does not restart it.
 */
export declare function registerPersistentAudio(elementId: string, dataUrl: string, mimetype: string | undefined, loop: boolean, volume: number, trimStartSec: number): void;
/** Stop and remove all persistent audio; call when leaving presentation mode. */
export declare function stopAllPersistentAudio(): void;
/**
 * Pause every currently-playing persistent track, remembering which ones
 * were playing so {@link resumeAllPersistentAudio} restarts only those.
 * Used by the presentation visibility handler when the tab is hidden.
 */
export declare function pauseAllPersistentAudio(): void;
/** Resume the tracks {@link pauseAllPersistentAudio} paused. */
export declare function resumeAllPersistentAudio(): void;
//# sourceMappingURL=media-persistent-audio.d.ts.map