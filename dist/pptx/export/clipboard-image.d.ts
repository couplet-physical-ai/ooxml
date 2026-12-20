/**
 * Copy a rendered PNG to the system clipboard (File > Copy Slide as Image).
 *
 * Safari only lets `navigator.clipboard.write` run while the user's click is
 * still being handled. Rendering a slide takes longer than that, so awaiting the
 * PNG first and then writing it was rejected with `NotAllowedError` on Safari and
 * iPadOS. The clipboard item is therefore created and written at once, with the
 * PNG as a promise the browser waits for. A browser whose `ClipboardItem`
 * refuses a promise gets the PNG once it is ready.
 */
/** Whether this browser can put an image on the clipboard. */
export declare function canCopyImageToClipboard(): boolean;
/**
 * Write the PNG that `png` resolves to onto the clipboard. Call it directly
 * from the click handler, before any `await`, and pass the render as a promise.
 */
export declare function copyPngToClipboard(png: Promise<Blob>): Promise<void>;
//# sourceMappingURL=clipboard-image.d.ts.map