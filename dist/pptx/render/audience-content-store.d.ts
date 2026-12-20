/**
 * audience-content-store: IndexedDB-based storage for sharing PPTX content
 * between the presenter tab and audience tab.
 *
 * When the presenter opens an audience window, the PPTX bytes are stored in
 * IndexedDB. The audience tab retrieves them on load and then cleans up.
 *
 * Framework-agnostic: every binding (React/Vue/Angular) re-exports these
 * symbols through a thin shim. The database, store, and key names are kept
 * identical across bindings so the cross-tab handoff stays wire-compatible
 * regardless of which binding opened the presenter window or renders the
 * audience tab.
 */
/** URL hash that marks the current tab as the audience display. */
export declare const AUDIENCE_HASH = "#pptx-audience";
/** Returns true if the current page was opened as an audience tab. */
export declare function isAudienceTab(): boolean;
/**
 * Parse the session nonce from the current page URL hash. Returns `null` if the
 * hash is not in the expected `#pptx-audience&nonce=<uuid>` form.
 */
export declare function parseAudienceNonce(): string | null;
/**
 * Store PPTX content bytes so the audience tab can retrieve them.
 * Called by the presenter before opening the audience window.
 */
export declare function storeAudienceContent(content: ArrayBuffer | Uint8Array, sessionId?: string): Promise<void>;
/**
 * Load PPTX content bytes stored by the presenter tab.
 * Returns `null` if nothing is stored.
 */
export declare function loadAudienceContent(sessionId?: string): Promise<Uint8Array | null>;
/**
 * Remove stored audience content (cleanup).
 */
export declare function clearAudienceContent(sessionId?: string): Promise<void>;
//# sourceMappingURL=audience-content-store.d.ts.map