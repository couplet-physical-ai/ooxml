import { type BuildingBlockResult } from './building-block-actions.js';
import { type FontEmbeddingDescriptor } from './font-embedding.js';
/**
 * Framework-free font-embedding workflow: the File > Fonts panel's options for a host-owned shell.
 * The viewer can keep or strip the fonts a deck already carries; it cannot add a font that is not
 * embedded (a browser does not hand over the bytes of an installed face), so turning embedding on
 * for a deck that embeds nothing is refused with `unsupported`.
 */
export interface FontEmbeddingState {
    /** Saving keeps (true) or strips (false) the embedded fonts. */
    embedFonts: boolean;
    /** The embedded typefaces the loaded deck carries. */
    embeddedFamilies: string[];
    /** The typefaces the slides use. */
    usedFamilies: string[];
    /** The option can be turned on; false when the deck embeds nothing. */
    canEmbed: boolean;
    /** i18n key explaining why `canEmbed` is false. */
    unavailableReasonKey?: string;
}
export declare function describeFontEmbeddingState(input: {
    embedFonts: boolean;
    embeddedFamilies: readonly string[];
    usedFamilies: readonly string[];
    descriptor?: FontEmbeddingDescriptor;
}): FontEmbeddingState;
export interface FontEmbeddingActions {
    state: FontEmbeddingState;
    /** Keep or strip the embedded fonts on save. */
    setEmbedFonts: (enabled: boolean) => BuildingBlockResult;
}
export interface FontEmbeddingActionsInput {
    state: FontEmbeddingState;
    refuse: () => BuildingBlockResult | undefined;
    /** The latest option value and whether embedding is possible. */
    latest: () => Pick<FontEmbeddingState, 'embedFonts' | 'canEmbed'>;
    apply: (enabled: boolean) => void;
    markDirty: () => void;
    complete: (result: BuildingBlockResult) => BuildingBlockResult;
}
export declare function buildFontEmbeddingActions(input: FontEmbeddingActionsInput): FontEmbeddingActions;
//# sourceMappingURL=building-block-font-embedding.d.ts.map