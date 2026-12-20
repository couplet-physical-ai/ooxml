import type { DocumentStorage } from 'ooxml-core/embedding';
/** Local-only display profile shown in File > Account. Never sent anywhere; purely cosmetic. */
export interface ViewerProfile {
    displayName: string;
    /** CSS color for the avatar bubble background, e.g. `'#c2431f'`. */
    avatarColor: string;
    /** Single character shown in the avatar bubble. Derived from `displayName` when omitted. */
    initial?: string;
}
export declare const DEFAULT_VIEWER_PROFILE: ViewerProfile;
/** Suggested avatar color swatches for the Account profile editor. */
export declare const AVATAR_COLOR_SWATCHES: readonly string[];
/** Derive the avatar-bubble initial from a profile, falling back to `'?'` for an empty name. */
export declare function resolveProfileInitial(profile: ViewerProfile): string;
/**
 * Optional hook point for hosts that want to wire a real sign-in flow into
 * File > Account. Disabled by default: the Account page renders nothing
 * extra unless a host explicitly opts in by passing `enabled: true`.
 * See docs/guide for wiring instructions.
 */
export interface AccountAuthConfig {
    enabled: boolean;
    onSignIn: () => void;
    signedInUser?: {
        name: string;
        email?: string;
        avatarUrl?: string;
    };
}
export interface LocalStorageUsageSummary {
    /** Number of presentations with a local autosave/recovery snapshot. */
    presentationCount: number;
    /** Total bytes across every stored snapshot. */
    totalBytes: number;
}
/**
 * Summarize recovery-snapshot usage for the Account > Storage & Privacy panel: the library's
 * IndexedDB store, or the host's recovery store when the viewer's `storage` has one (empty when
 * that host does not list its copies).
 */
export declare function getLocalStorageUsageSummary(storage?: DocumentStorage | null): Promise<LocalStorageUsageSummary>;
/**
 * Delete every locally stored presentation/recovery snapshot and persisted
 * viewer preference (theme/locale/profile). Irreversible; callers should
 * confirm with the user before invoking this.
 */
export declare function clearAllLocalViewerData(storage?: DocumentStorage | null): Promise<void>;
/** Persist an updated profile via the shared viewer-prefs store. */
export declare function saveViewerProfile(profile: ViewerProfile): void;
//# sourceMappingURL=account.d.ts.map