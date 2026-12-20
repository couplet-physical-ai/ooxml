import type { ViewerProfile } from './account.js';
import type { DrawPenPreset } from './draw-canvas.js';
import type { StoredViewerOptions } from './options/viewer-options.js';
/**
 * `localStorage`-backed viewer chrome preferences (theme/locale/profile),
 * shared by every binding.
 *
 * This is the persistence layer behind File > Options' Appearance/Language
 * tabs and File > Account's profile editor when a host doesn't supply its
 * own `onThemeChange`/`onLocaleChange`/`onProfileChange` callbacks - i.e. the
 * "standalone" fallback path. Hosts that do wire those callbacks own
 * persistence themselves and this module is never touched.
 */
export declare const VIEWER_PREFS_STORAGE_KEY = "pptx-viewer-prefs";
export interface StoredViewerPrefs {
    /** Key into the shared `THEME_CATALOG` (or a host-supplied `availableThemes` catalog). */
    themeKey?: string;
    /** Locale code, e.g. `'fr'`. */
    localeCode?: string;
    /** Local-only display profile shown in File > Account. */
    profile?: ViewerProfile;
    /** Sparse File > Options diff against `DEFAULT_VIEWER_OPTIONS`. */
    options?: StoredViewerOptions;
    inkPens?: DrawPenPreset[];
}
/** Read all persisted viewer preferences. Returns `{}` when unavailable, unset, or corrupt. */
export declare function readStoredViewerPrefs(): StoredViewerPrefs;
/** Merge `patch` into the persisted viewer preferences. Silently no-ops when storage is unavailable. */
export declare function writeStoredViewerPrefs(patch: Partial<StoredViewerPrefs>): void;
/** Remove all persisted viewer preferences. Silently no-ops when storage is unavailable. */
export declare function clearStoredViewerPrefs(): void;
//# sourceMappingURL=viewer-prefs-storage.d.ts.map