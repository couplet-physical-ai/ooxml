export type SmartArtKit = typeof import('./smartart-kit.js');
/** The SmartArt UI when it has loaded, else undefined. */
export declare const loadedSmartArtKit: () => SmartArtKit | undefined;
/** Loads the SmartArt UI once; a failed load is retried by the next call. */
export declare function loadSmartArtKit(): Promise<SmartArtKit>;
