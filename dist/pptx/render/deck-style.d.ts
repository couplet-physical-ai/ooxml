/**
 * Design galleries applied to the deck state, and the hover preview of the same results.
 *
 * Every binding holds the same four pieces of state a Design gallery changes: the slides, the
 * master/layout elements drawn behind them, the theme and its colour map. {@link previewGalleryResult}
 * computes the state a result would produce without touching the handler, {@link commitGalleryResult}
 * writes it to the handler too, and {@link createGalleryPreviewController} shows a preview over
 * the live state and puts the original back, never recording history.
 *
 * @module render/deck-style
 */
import type { BackgroundStyleApplication, BackgroundStyleScope, PptxElement, PptxSlide, PptxTheme, PptxThemeColorScheme, PptxThemeFontScheme, PptxThemeFormatScheme, StyleReferenceReResolution } from 'ooxml-core/pptx';
import type { RibbonGalleryApplyResult } from './ribbon-galleries/gallery-types.js';
/** The state a Design gallery changes. */
export interface DeckStyleState {
    slides: PptxSlide[];
    templateElementsBySlideId: Record<string, PptxElement[]>;
    theme: PptxTheme | undefined;
    themeColorMap: Record<string, string> | undefined;
}
/** Where a "selected slides" background style lands. */
export interface DeckStyleTarget {
    /** Ids of the slides the thumbnail panel has selected (the active slide when none). */
    selectedSlideIds: readonly string[];
}
/** The handler operations the Design galleries need (the `PptxHandler` has all of them). */
export interface DeckStyleHandler {
    applyTheme(colorScheme: PptxThemeColorScheme, fontScheme: PptxThemeFontScheme, themeName?: string): Promise<void>;
    updateThemeColorScheme(colorScheme: PptxThemeColorScheme): Promise<void>;
    updateThemeFontScheme(fontScheme: PptxThemeFontScheme): Promise<void>;
    applyThemeEffectScheme(id: string): Promise<PptxThemeFormatScheme | undefined>;
    applyThemeFormatSchemeXml(fmtSchemeXml: string): Promise<PptxThemeFormatScheme | undefined>;
    reResolveThemeStyleReferences(slides: readonly PptxSlide[], templateElementsBySlideId: Readonly<Record<string, PptxElement[]>>, effectSchemeId?: string): StyleReferenceReResolution;
    applyBackgroundStyleToSlides(slides: readonly PptxSlide[], templateElementsBySlideId: Readonly<Record<string, PptxElement[]>>, index: number, scope: BackgroundStyleScope): BackgroundStyleApplication | undefined;
    commitMasterBackgroundStyle(index: number): Promise<boolean>;
}
/**
 * The state `result` produces from `base`, computed without changing the handler (a preview), or
 * `undefined` when the result changes nothing a preview can show (an element patch, a command).
 */
export declare function previewGalleryResult(result: RibbonGalleryApplyResult, base: DeckStyleState, handler: DeckStyleHandler | null | undefined, target: DeckStyleTarget): DeckStyleState | undefined;
/**
 * A Design gallery result that commits through {@link DeckStyleHost.commit}: the Themes, Colors
 * and Fonts picks, the effect and background picks and a variant's sequence of them. The commit
 * settles the hover preview first, re-resolves from the state the preview started from (a binding
 * whose last render still shows the preview would re-resolve from the previewed theme and change
 * nothing), writes only what the pick changes into the handler and records one undo step, so every
 * binding routes these through it rather than by a path of its own.
 */
export declare function commitsThroughDeckStyle(result: RibbonGalleryApplyResult): boolean;
/**
 * Write `result` to the handler (the theme part, the master) and return the state it produces
 * from `base`, or `undefined` when there is nothing for the deck state to take. Theme part writes
 * go on the handler's theme write queue (`render/theme-history`), so a save asked for while one
 * runs waits for it.
 */
export declare function commitGalleryResult(result: RibbonGalleryApplyResult, base: DeckStyleState, handler: DeckStyleHandler | null | undefined, target: DeckStyleTarget): Promise<DeckStyleState | undefined>;
/** What a binding gives the preview controller. */
export interface GalleryPreviewAdapter {
    /** The live state. */
    read(): DeckStyleState;
    /**
     * Show `state` over the live state without recording an undo step, marking the deck dirty,
     * autosaving or sending it to collaborators.
     */
    show(state: DeckStyleState): void;
    /** `true` before the first `show` of a preview, `false` after the original is back. */
    hold?(on: boolean): void;
}
export interface GalleryPreviewController {
    /** Show `state` (computed from {@link GalleryPreviewController.base}); `undefined` ends the preview. */
    preview(state: DeckStyleState | undefined): void;
    /** Put the original back. */
    end(): void;
    /**
     * Stop previewing before a commit and return the state the commit starts from: the original
     * when a preview was showing, else `undefined` (read the live state).
     */
    settle(): DeckStyleState | undefined;
    /** The state a preview is computed from: the original while one shows, else the live state. */
    base(): DeckStyleState;
    /** The original while a preview shows (what collaboration and autosave must keep seeing). */
    held(): DeckStyleState | undefined;
    readonly active: boolean;
}
/** Show previews over the live state and restore it afterwards. */
export declare function createGalleryPreviewController(adapter: GalleryPreviewAdapter): GalleryPreviewController;
/**
 * The theme, colour map and active slide a gallery is built from. While a hover preview shows
 * these are the original deck's, not the previewed one, so the tiles stay put under the pointer
 * and a pick means what its tile showed.
 */
export declare function galleryDeckView(held: DeckStyleState | undefined, live: {
    theme: PptxTheme | undefined;
    themeColorMap: Record<string, string> | undefined;
    activeSlide: PptxSlide | null | undefined;
}): {
    theme: PptxTheme | undefined;
    themeColorMap: Record<string, string> | undefined;
    activeSlide: PptxSlide | null | undefined;
};
/**
 * For a watcher that runs after the fact (a Svelte or Angular effect) and cannot be paused
 * across a hover preview: tells an edit from the preview showing and from the original coming
 * back. `key` identifies the document (the identities of the slide and template stores).
 */
export declare function createPreviewEditGuard(): {
    isEdit(key: readonly unknown[], held: boolean): boolean;
};
/** What a binding gives {@link createDeckStyleHost}; read afresh on every call. */
export interface DeckStyleHostOptions extends GalleryPreviewAdapter {
    handler(): DeckStyleHandler | null | undefined;
    selectedSlideIds(): readonly string[];
    /** Take a committed state into the binding: its state, an undo step and the dirty flag. */
    apply(state: DeckStyleState): void;
}
export interface DeckStyleHost {
    /** Show what `result` would do (hover); `null` or an unpreviewable result ends the preview. */
    preview(result: RibbonGalleryApplyResult | null): void;
    /** Put the live state back (the pointer left the tiles or the gallery closed). */
    endPreview(): void;
    /**
     * Stop previewing before the binding commits by its own path; the state is back to what it was.
     * Returns the state a preview started from, when one was showing.
     */
    settle(): DeckStyleState | undefined;
    /** Commit `result`; resolves `false` when nothing could take it. */
    commit(result: RibbonGalleryApplyResult): Promise<boolean>;
    /** The original while a preview shows. */
    held(): DeckStyleState | undefined;
}
/**
 * The preview and commit halves of the Design galleries over a binding's state. `options` is
 * called on every use, so a framework that rebuilds its closures per render passes a getter.
 */
export declare function createDeckStyleHost(options: () => DeckStyleHostOptions): DeckStyleHost;
//# sourceMappingURL=deck-style.d.ts.map