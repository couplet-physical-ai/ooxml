/**
 * A theme change as an undo step, for every binding.
 *
 * A Design gallery pick, the theme editor and a colour or font scheme edit change the deck's theme
 * as well as its slides. Undo must take both back: the slides come back with the history snapshot,
 * but the theme lives in the binding's theme state and, for a save, in the handler's theme parts.
 * So each binding records {@link historyTheme} with every snapshot, and an undo or redo that
 * {@link crossedHistoryTheme crosses} a theme change puts the binding's theme back and writes only
 * the parts that differ into the handler ({@link restoreCrossedTheme}).
 *
 * The record carries the deck's format scheme too, which a Design > Effects pick changes on its own:
 * a restore across one writes the recorded scheme back as the part held it (the handler's
 * `restoreThemeFormatScheme`).
 *
 * A theme applied by path (`render/theme-by-path`) points slide masters at another theme part, so the
 * record also holds each master's theme part ({@link historyTheme} with the masters), and a restore
 * that crosses such a switch points the masters back before it writes anything: Undo returns to
 * the old part instead of writing the old schemes into the new one. The record describes the deck's
 * part only, so what such a restore still writes goes into that part alone.
 *
 * Each theme part write reads, edits and writes the part back, so the writes on one handler run one
 * after another ({@link queueThemeWrite}), and every save waits for the ones queued before it
 * ({@link settleThemeWrites}, which `saveDeckWithPassword` calls).
 *
 * @module render/theme-history
 */
import type { PptxThemeColorScheme, PptxThemeFontScheme, PptxThemeFormatScheme, PptxThemeOption } from 'ooxml-core/pptx';
export { queueThemeWrite, settleThemeWrites } from './theme-write-queue.js';
/**
 * The part of a theme an undo step records: the colour scheme, the font scheme and the name, which
 * are what the Design galleries, the theme editor and the assistant change, and the format scheme
 * (Design > Effects).
 */
export interface HistoryTheme {
    colorScheme?: PptxThemeColorScheme;
    fontScheme?: PptxThemeFontScheme;
    /**
     * The deck's format scheme. Two records hold the same one when it is the same element, however
     * the colours of its placeholder styles resolved when each was read (`formatSchemeKey`).
     */
    formatScheme?: PptxThemeFormatScheme;
    name?: string;
    /** Each slide master's theme part, by master path, in master order (the first is the deck's). */
    masterThemePaths?: Readonly<Record<string, string>>;
}
/** A slide master as a binding keeps it: its path and the theme part it uses. */
export interface HistoryMaster {
    readonly path: string;
    readonly themePath?: string | undefined;
}
/** Any theme-shaped value: a binding's `PptxTheme`, or the looser record some bindings keep. */
interface ThemeLike {
    colorScheme?: unknown;
    fontScheme?: unknown;
    formatScheme?: unknown;
    name?: unknown;
}
/**
 * The part of `theme` an undo step records, as a copy, and with `slideMasters` the theme part each
 * master uses. Built in a fixed key order, so two records of the same theme serialise to the same
 * JSON.
 */
export declare function historyTheme(theme: ThemeLike, slideMasters?: readonly HistoryMaster[] | undefined): HistoryTheme;
export declare function historyTheme(theme: ThemeLike | null | undefined, slideMasters?: readonly HistoryMaster[] | undefined): HistoryTheme | undefined;
/**
 * The theme an undo or redo from `current` to `target` has to put back, or `undefined` when the
 * step crosses no theme change (or `target` recorded none).
 */
export declare function crossedHistoryTheme(current: HistoryTheme | undefined, target: HistoryTheme | undefined): HistoryTheme | undefined;
/**
 * `theme` carrying exactly the recorded parts of `target`: a part `target` does not have is
 * removed, so the restored theme records the same as the snapshot it came from, and the format
 * scheme when `target` records another one. Everything else on the theme is kept.
 */
export declare function withHistoryTheme<T extends ThemeLike>(theme: T | null | undefined, target: HistoryTheme): T;
/**
 * `slideMasters` with each master the record names back on its recorded theme part: the same array
 * when none differs (a step that crosses no theme by path switch).
 */
export declare function withHistoryMasterThemes<M extends HistoryMaster>(slideMasters: readonly M[], target: HistoryTheme | undefined): readonly M[];
/** One theme part's schemes and name, as the handler reads them (`getThemePartSchemes`). */
export interface ThemePartSchemes {
    readonly path: string;
    readonly name?: string | undefined;
    readonly colorScheme: PptxThemeColorScheme;
    readonly fontScheme: PptxThemeFontScheme;
    readonly formatScheme?: PptxThemeFormatScheme | undefined;
}
/**
 * The handler operations that write the recorded parts (the `PptxHandler` has them all). A scheme
 * edit writes every part a slide master uses, or only `themePaths`.
 */
export interface ThemePartWriter {
    updateThemeColorScheme(colorScheme: PptxThemeColorScheme, themePaths?: readonly string[]): Promise<void>;
    updateThemeFontScheme(fontScheme: PptxThemeFontScheme, themePaths?: readonly string[]): Promise<void>;
    updateThemeName(name: string, themePaths?: readonly string[]): Promise<void>;
    /** Put back a format scheme a theme part held before (undo and redo of an Effects pick). */
    restoreThemeFormatScheme(formatScheme: PptxThemeFormatScheme, themePaths?: readonly string[]): Promise<unknown>;
    /** Point one slide master at a theme part (undo and redo of a theme by path switch). */
    setSlideMasterTheme(masterPath: string, themePath: string): Promise<void>;
    /** One theme part's schemes and name as the part holds them now. */
    getThemePartSchemes(themePath: string): Promise<ThemePartSchemes | undefined>;
}
/** One theme part write. */
export type ThemePartWrite = {
    readonly part: 'colorScheme';
    readonly colorScheme: PptxThemeColorScheme;
} | {
    readonly part: 'fontScheme';
    readonly fontScheme: PptxThemeFontScheme;
} | {
    readonly part: 'formatScheme';
    readonly formatScheme: PptxThemeFormatScheme;
} | {
    readonly part: 'name';
    readonly name: string;
};
/**
 * The writes that take the handler's theme parts from `from` to `to`: only the parts that differ,
 * so undoing a fonts pick leaves the colour scheme part (and its `sysClr` slots) as it is. The
 * parsed theme carries no name, so `loadedName` (see {@link loadedThemeName}) stands in for a
 * theme without one: going back to the loaded theme puts its name back.
 */
export declare function themePartWrites(from: HistoryTheme | undefined, to: HistoryTheme, loadedName?: string): ThemePartWrite[];
/**
 * The name the deck's primary theme part (the first master's) was loaded with; the parsed theme
 * carries none.
 */
export declare function loadedThemeName(themeOptions: readonly Pick<PptxThemeOption, 'path' | 'name'>[] | undefined, slideMasters: readonly {
    readonly themePath?: unknown;
}[] | undefined): string | undefined;
/**
 * Write {@link themePartWrites} into `handler`, after every write queued on it before. When `to`
 * has masters on other theme parts (a step across a theme by path switch) they are pointed back
 * first, and only what then still differs from the deck's part (the first master's) is written,
 * into that part alone: Undo returns to the old part rather than writing the old schemes into the
 * new one, and leaves the parts of the other masters, which the record does not describe, alone.
 */
export declare function writeThemeParts(handler: ThemePartWriter | null | undefined, from: HistoryTheme | undefined, to: HistoryTheme, loadedName?: string): Promise<void>;
/**
 * An undo or redo moved from `current` to `target`: when it crosses a theme change, queue the
 * writes of the parts that differ on `handler` and return `theme` carrying `target`'s recorded
 * parts, for the binding to put back. `undefined` when the step crosses no theme change.
 */
export declare function restoreCrossedTheme<T extends ThemeLike>(theme: T | null | undefined, current: HistoryTheme | undefined, target: HistoryTheme | undefined, handler: ThemePartWriter | null | undefined, loadedName?: string): T | undefined;
//# sourceMappingURL=theme-history.d.ts.map