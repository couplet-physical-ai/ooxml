/**
 * Offer the copied slides' text (and picture) to other applications when the package itself cannot
 * go to the system clipboard. Best effort: it never rejects, since the package is kept in the page.
 * The first write starts synchronously so it stays inside the user's gesture.
 */
export declare function writeSystemPreview(clipboard: Clipboard | undefined, canWriteItems: boolean, preview: string, picture: Promise<Blob> | undefined, rich?: Record<string, Blob>): Promise<void>;
/**
 * The slide package to paste: the system clipboard's first (another tab or window may have copied
 * it), then the one copied in this page. A system read that fails (no permission, Safari's paste
 * prompt dismissed) is reported only when the page holds no package either.
 */
export declare function readSlidePackage(clipboard: Clipboard | undefined): Promise<Uint8Array>;
//# sourceMappingURL=slide-package-transport.d.ts.map