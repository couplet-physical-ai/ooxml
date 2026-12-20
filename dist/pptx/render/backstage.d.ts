import type { PptxSlide } from 'ooxml-core/pptx';
import type { DocumentStorage } from 'ooxml-core/embedding';
/** The recent-files search control is visually owned by its outer frame. */
export declare const BACKSTAGE_SEARCH_CLASSES: {
    readonly box: 'mt-8 flex h-10 w-full max-w-[540px] items-center gap-2 border border-input bg-card px-3 text-muted-foreground focus-within:border-ring';
    readonly icon: 'size-4 shrink-0';
    readonly input: 'h-full min-w-0 flex-1 border-0 bg-transparent text-[13px] text-card-foreground outline-none placeholder:text-muted-foreground';
};
/** Shared Tailwind treatment for the File backstage navigation rows. */
export declare const BACKSTAGE_NAV_CLASSES: {
    readonly row: 'flex min-h-10 shrink-0 items-center gap-3 border-l-2 px-4 text-left text-[12px] max-md:whitespace-nowrap max-md:border-l-0 max-md:border-b-2 max-md:px-3';
    readonly active: 'border-primary bg-card text-primary';
    readonly inactive: 'border-transparent hover:bg-accent';
};
/** The back row is short and clickable across the full desktop rail. */
export declare const BACKSTAGE_BACK_CLASSES: {
    readonly row: 'flex h-10 shrink-0 border-b border-border max-md:h-12 max-md:w-12 max-md:border-b-0 max-md:border-r';
    readonly button: 'grid h-10 w-full place-items-center text-xl hover:bg-accent max-md:h-12 max-md:w-12';
};
export type BackstagePage = 'home' | 'new' | 'open' | 'info' | 'save' | 'saveAs' | 'print' | 'share' | 'export' | 'close' | 'account' | 'options';
export interface BackstageRecentFile {
    key: string;
    name: string;
    location: string;
    timestamp: number;
    size: number;
}
export interface BackstageTemplate {
    id: string;
    name: string;
    description: string;
    /** Dictionary key for `name`, so bindings can render a translated gallery. */
    nameKey: string;
    /** Dictionary key for `description`. */
    descriptionKey: string;
    preview: string;
}
/**
 * Look up a dotted UI string. Matches the call shape every binding's
 * translation function already has (react-i18next / vue-i18n `t`,
 * ngx-translate's `instant`, and the Vanilla/Svelte `Translator`), so a
 * binding can pass its own `t` straight through.
 */
export type BackstageTranslate = (key: string, params?: Record<string, string | number>) => string;
/**
 * `label` stays the English fallback so a host that renders the nav without a
 * dictionary still gets readable text; `labelKey` is what the bindings feed to
 * their translator. Both live here rather than in five view layers so the nav
 * cannot drift between bindings.
 */
export declare const BACKSTAGE_NAV: ReadonlyArray<{
    id: BackstagePage;
    label: string;
    labelKey: string;
    group?: 'footer';
}>;
export declare const BACKSTAGE_TEMPLATES: readonly BackstageTemplate[];
/** Build a fresh one-slide deck from a backstage template selection. */
export declare function createBackstagePresentation(templateId: string): PptxSlide[];
/**
 * Recent autosave snapshots, newest first. `translate` only covers the two
 * fallback labels for a snapshot with no usable path; pass the binding's `t`
 * so those read in the user's language rather than English.
 *
 * @param limit File > Options > Advanced > "Quickly access this number of
 *   Recent Documents" (`options.advanced.recentPresentationsCount`, 0-50).
 *   Truncates the list to this many entries; `0` returns an empty list
 *   (PowerPoint's own semantics for the setting). Omit to keep every stored
 *   snapshot (existing callers that predate the option).
 */
export declare function listBackstageRecentFiles(translate?: BackstageTranslate, limit?: number, storage?: DocumentStorage | null): Promise<BackstageRecentFile[]>;
/**
 * Load a recent file's bytes for File > Open > Recent.
 *
 * Like the picker (see `openPptxFile`), the reopened deck is remembered for
 * this browser tab: the viewer swaps it in without telling the host, so a host
 * that restores on load would otherwise reopen the deck it handed in.
 */
export declare function readBackstageRecentFile(key: string, storage?: DocumentStorage | null): Promise<Uint8Array | undefined>;
/**
 * Relative "date modified" for a recent-files row. `translate` is optional so
 * existing two-argument calls keep working; without it the English wording is
 * used, which is also what the unit tests pin.
 */
export declare function formatBackstageDate(timestamp: number, now?: number, translate?: BackstageTranslate): string;
export declare function formatBackstageSize(bytes: number): string;
//# sourceMappingURL=backstage.d.ts.map