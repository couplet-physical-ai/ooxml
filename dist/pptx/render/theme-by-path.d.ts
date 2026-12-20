import type { PptxElement, PptxSlide } from 'ooxml-core/pptx';
import type { DeckStyleHandler } from './deck-style.js';
import type { ThemePartWriter } from './theme-history.js';
/** The handler operations the switch needs (the `PptxHandler` has them all). */
export type ThemeByPathHandler = Pick<ThemePartWriter, 'getThemePartSchemes' | 'setSlideMasterTheme'> & Pick<DeckStyleHandler, 'reResolveThemeStyleReferences'>;
/** A slide master as a binding keeps it (`PptxSlideMaster` fits). */
export interface ThemeByPathMaster {
    readonly path: string;
    readonly themePath?: string | undefined;
    readonly layoutPaths?: readonly string[] | undefined;
    readonly layouts?: readonly {
        readonly path: string;
    }[] | undefined;
}
/** Any theme-shaped value: a binding's `PptxTheme`, or the looser record some bindings keep. */
interface ThemeLike {
    colorScheme?: unknown;
    fontScheme?: unknown;
    formatScheme?: unknown;
    name?: unknown;
}
export interface ThemeByPathInput<M extends ThemeByPathMaster, T extends ThemeLike> {
    /** The theme part to switch to (`PptxThemeOption.path`). */
    readonly themePath: string;
    /** Every master, or only the first one (the inspector's two buttons). */
    readonly applyToAllMasters: boolean;
    readonly slides: readonly PptxSlide[];
    /** The binding's masters, in deck order: the first one's part is the deck's theme. */
    readonly slideMasters: readonly M[];
    /** The binding's deck theme (the first master's). */
    readonly theme: T | null | undefined;
    /** The master/layout element layer, for bindings that keep it apart from the slides. */
    readonly templateElementsBySlideId?: Readonly<Record<string, PptxElement[]>> | undefined;
}
/** What a binding commits, as one undo step. */
export interface ThemeByPathChange<M extends ThemeByPathMaster, T extends ThemeLike> {
    /** Every slide; those on a master that kept its part are the same objects. */
    readonly slides: PptxSlide[];
    /** The template layer re-resolved the same way (empty when the input had none). */
    readonly templateElementsBySlideId: Record<string, PptxElement[]>;
    /** The masters, re-targeted ones on the new part. */
    readonly slideMasters: M[];
    /**
     * When the first master was re-targeted, the deck theme carrying the new part's colour, font and
     * format schemes and name, and the colour map built from it. Absent when the deck theme is
     * unchanged.
     */
    readonly deckTheme?: {
        readonly theme: T;
        readonly themeColorMap: Record<string, string>;
    };
}
/**
 * Point the masters at `themePath` in `handler` and return what the binding commits, or
 * `undefined` when there is nothing to do (no handler, no such part, or every target master is on
 * it already). Runs on the handler's theme write queue: it waits for the theme writes queued
 * before it, and a save waits for it.
 */
export declare function applyThemeByPath<M extends ThemeByPathMaster, T extends ThemeLike>(handler: ThemeByPathHandler | null | undefined, input: ThemeByPathInput<M, T>): Promise<ThemeByPathChange<M, T> | undefined>;
export {};
//# sourceMappingURL=theme-by-path.d.ts.map