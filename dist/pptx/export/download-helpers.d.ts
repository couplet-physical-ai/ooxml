/**
 * Browser download helpers shared by every binding's export pipeline. These are
 * the only DOM-touching helpers in the shared export subtree: they create a
 * transient `<a download>`, click it, and revoke the object URL after a short
 * delay. {@link downloadBlob} and {@link downloadDataUrl} run every filename
 * through the `sanitizeDownloadFilename` guard (null/traversal/length)
 * themselves, so no binding can accidentally skip it.
 *
 * The standard revoke delay is 200ms: long enough for the browser to begin the
 * download, short enough not to leak the object URL.
 */
/**
 * Strip control characters, filesystem-reserved characters, and path-traversal
 * sequences from a user-supplied download filename. CR/LF in particular can
 * corrupt `Content-Disposition` headers when a server-side proxy re-emits the
 * download name; leading dots can produce hidden files; the rest are simply
 * disallowed by Windows or unsafe to render in UI.
 *
 * Empty / whitespace-only input (or a non-string) falls back to
 * `presentation.pptx`. Over-long names are truncated to 200 chars, preserving a
 * short trailing extension when present.
 *
 * @param input - The raw, possibly hostile filename.
 * @returns A filesystem-safe download name (never empty).
 */
export declare function sanitizeDownloadFilename(input: string | undefined | null): string;
/**
 * Derive the base (extensionless) file name for an export download from a
 * user-supplied source file name: trims whitespace, strips one trailing
 * extension from `extensions` (case-insensitive), and falls back to
 * `presentation` when `sourceName` is `undefined` or the result is empty.
 *
 * Used by every binding's export controller to turn a loaded deck's source
 * name (e.g. `Deck.pptx`) into the stem for its own export downloads (e.g.
 * `Deck-slide-1.png`, `Deck.gif`) without doubling up the extension.
 *
 * @param sourceName - The raw source file name, or `undefined` when none is
 *   known yet.
 * @param extensions - Extensions to strip, without the leading dot. Defaults
 *   to the full export-surface set (`pptx`, `pdf`, `png`, `gif`, `webm`, `mp4`).
 */
export declare function resolveExportBaseName(sourceName: string | undefined, extensions?: readonly string[]): string;
/**
 * Trigger a browser download for a Blob. `filename` is run through
 * {@link sanitizeDownloadFilename} before being applied, so every binding gets
 * a safe `Content-Disposition`/on-disk name regardless of whether it sanitized
 * the name itself: a source deck's own (attacker-controllable) file name can
 * reach this call unsanitized via `resolveExportBaseName`, so this is the one
 * place the guard cannot be skipped.
 *
 * @param blob     - The content to download.
 * @param filename - The suggested download name (sanitized before use).
 */
export declare function downloadBlob(blob: Blob, filename: string): void;
/**
 * Trigger a browser download for a data-URL string. `filename` is run through
 * {@link sanitizeDownloadFilename} before being applied; see {@link downloadBlob}.
 *
 * Anything but a `data:` or `blob:` URL is ignored: a link with another scheme,
 * such as `javascript:`, would be followed instead of downloaded.
 *
 * @param dataUrl  - The `data:` (or object) URL to download.
 * @param filename - The suggested download name (sanitized before use).
 */
export declare function downloadDataUrl(dataUrl: string, filename: string): void;
/**
 * Convert a `data:` URL into a {@link Blob}, preserving its MIME type. Handles
 * both base64 and percent-encoded payloads. Returns `undefined` for a non-data
 * URL or a payload that cannot be decoded, so callers can fall back gracefully.
 *
 * @param dataUrl - A `data:` URL string.
 */
export declare function dataUrlToBlob(dataUrl: string): Blob | undefined;
/**
 * Open an embedded payload in a new browser tab. The tab shares this page's
 * origin, so only a `data:` URL whose own type is inert in a browser (PDF,
 * plain text, CSV, JSON, raster images; see `isBrowserOpenableDataUrl` in
 * `ooxml-core/opc`) is opened. Any other URL or type is refused, whatever a
 * separate MIME field claims. Chromium (and other browsers) silently refuse to
 * navigate a new top-level browsing context straight to a `data:` URL, so the
 * payload is converted to a Blob object URL first and revoked after
 * {@link OPEN_REVOKE_DELAY_MS}, once the new document has had time to fetch it.
 *
 * @param url - The payload URL (a recovered `data:` URL).
 * @returns Whether a tab was opened; a caller offers a download otherwise.
 */
export declare function openUrlInNewTab(url: string): boolean;
/**
 * Show an embedded payload the way a browser can: in a new tab when
 * {@link openUrlInNewTab} allows it and `download` is false, otherwise as a
 * file download. Every binding's OLE verb runs through this, so a payload no
 * tab may open still reaches the user, as a file.
 */
export declare function openOrDownloadPayload(url: string, fileName: string, download?: boolean): void;
//# sourceMappingURL=download-helpers.d.ts.map