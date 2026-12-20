import type { WebKitEnvironment } from '../render/webkit-engine.js';
/** How long the hidden print iframe survives if `afterprint` never fires. */
export declare const PRINT_FRAME_FALLBACK_TTL_MS = 60000;
/** Options for {@link printHtmlDocument}. */
export interface PrintHtmlOptions {
    /** The document the hidden iframe is mounted in (defaults to `document`). */
    doc?: Document;
    /** The browser to decide for (defaults to `navigator`); a test seam. */
    env?: WebKitEnvironment;
}
/** Whether this browser must print through a window rather than an iframe (iOS and iPadOS). */
export declare function printNeedsWindow(env?: WebKitEnvironment | undefined): boolean;
/**
 * Print `htmlDocument`. Returns `false` when the print surface could not be opened (on iOS, a
 * blocked popup), so the caller can tell the user to allow popups.
 */
export declare function printHtmlDocument(htmlDocument: string, options?: PrintHtmlOptions): boolean;
//# sourceMappingURL=print-frame.d.ts.map