/**
 * Open a blank print window right now, synchronously, still inside the
 * click's call stack, with a placeholder page. Returns `null` if the popup
 * was blocked (fully disabled popups, say) -- callers should surface that to
 * the user (e.g. "allow popups for this site to print") rather than silently
 * doing nothing.
 *
 * @param preparingLabel - Host-translated "Preparing to print…" text shown
 *   in the placeholder while the real document is assembled.
 */
export declare function openPendingPrintWindow(preparingLabel: string): Window | null;
/**
 * `htmlDocument` with a policy that lets no script run in it. This window is same-origin with the
 * app (it is opened blank and written to), so a script that slipped into the print markup would
 * run with the app's access; no print document needs one. The policy goes as early as the markup
 * allows (after `<head>`, else `<html>`, else the doctype) so a doctype stays first.
 */
export declare function withoutScriptPolicy(htmlDocument: string): string;
/**
 * Write the final print document into an already-open print window (from
 * {@link openPendingPrintWindow}, or opened directly for a path that never
 * awaits anything first), focus it, and trigger the print dialog.
 */
export declare function finishPrintWindow(printWindow: Window, htmlDocument: string): void;
/** How long to wait for the print window's `load` event before printing anyway. */
export declare const PRINT_WINDOW_LOAD_FALLBACK_MS = 2000;
/** How long a loaded print document may wait for its own `@font-face` faces. */
export declare const PRINT_FONTS_WAIT_MS = 1500;
/**
 * Run `print` once `doc`'s fonts have loaded when some are still loading (a document that brings
 * its own `@font-face` rules, such as the host fonts of a vector print), at most
 * {@link PRINT_FONTS_WAIT_MS}; at once otherwise.
 */
export declare function printWhenFontsReady(doc: Document | undefined, print: () => void): void;
/**
 * Print `printWindow` once its document has loaded (its pictures and fonts are in, which a fixed
 * delay did not guarantee, and iOS ignores a `print()` that runs before load), then close it after
 * printing. Prints once: on `load`, at once when the document is already complete, or after
 * {@link PRINT_WINDOW_LOAD_FALLBACK_MS} if `load` never fires.
 */
export declare function printWhenLoaded(printWindow: Window): void;
/**
 * Open a print window and write a complete document into it in one
 * synchronous call. Only safe for a path that never `await`s before this
 * point (outline; direct SVG slides) -- one that does needs the
 * `openPendingPrintWindow`/`finishPrintWindow` split instead, called before
 * and after its `await`s respectively.
 */
export declare function openPrintWindow(htmlDocument: string): boolean;
//# sourceMappingURL=print-window.d.ts.map