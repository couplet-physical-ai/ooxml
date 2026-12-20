/** Minimal browser FontFaceSet surface used by the viewer bindings. */
export interface FontAvailabilitySource {
    readonly ready: PromiseLike<unknown>;
    check(font: string): boolean;
}
/** Check whether a font family resolves through the browser font set. */
export declare function isFontFamilyAvailable(family: string, source?: FontAvailabilitySource | undefined): boolean;
/** Wait for fonts to settle, then return every locally available family. */
export declare function scanAvailableFontFamilies(families: readonly string[], source?: FontAvailabilitySource | undefined): Promise<Set<string>>;
