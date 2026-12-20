/**
 * Prepare html2canvas's cloned capture document.
 *
 * `original` is the live element handed to html2canvas; `doc` and `clonedEl`
 * are what its `onclone` callback receives. Order matters:
 *
 * 0. The clone's linked style sheets finish loading (see
 *    `clonedStyleSheetsLoaded`), and the cloned element keeps the live
 *    element's layout width (see `html2canvasCaptureScope`).
 * 1. 3D views settle on the live tree, then each cloned view is replaced by an
 *    `<img>` of its canvas plus its DOM overlay. This runs first, while the
 *    live and cloned trees still pair up in document order.
 * 2. Editor-only nodes (`data-export-ignore`) are removed and the recorded
 *    pre-selection paint is restored, exactly as the `foreignObject` path does.
 * 3. Colours html2canvas cannot parse are normalised to sRGB.
 * 4. CSS features html2canvas cannot paint are flattened.
 */
export declare function prepareHtml2CanvasClone(original: HTMLElement, doc: Document, clonedEl: HTMLElement): Promise<void>;
/** How long a capture waits for the clone's style sheets before it paints with what it has. */
export declare const CLONE_STYLE_SHEET_TIMEOUT_MS = 5000;
/**
 * Wait until the clone's linked style sheets apply, then for the fonts they declare.
 *
 * html2canvas-pro copies a `<style>` by its rules but a `<link rel="stylesheet">` as the bare
 * element, so its iframe fetches and parses the sheet again, and it calls `onclone` once the
 * document is complete without waiting for that. A capture could then lay the clone out before
 * the host page's sheets applied (usually the first capture of a page; later ones reuse the cached
 * sheet in time), and anything styled by them painted differently in that export alone. Only
 * sheets that loaded in the live page are awaited, so one that failed there costs nothing, and
 * the wait is bounded.
 */
export declare function clonedStyleSheetsLoaded(liveDocument: Document, cloneDocument: Document, timeoutMs?: number): Promise<void>;
/**
 * The `ignoreElements` every binding hands html2canvas-pro.
 *
 * html2canvas-pro clones the whole document, every element and open shadow root, before it paints
 * the one element it captures. Under a viewer with its chrome mounted that clone is most of a
 * capture (seconds, all on the main thread), and nothing outside the captured element is painted.
 * This keeps the captured element's subtree (through shadow roots and slots), the chain of its
 * ancestors, whose styles it inherits, and every style sheet with the path to it (the clone lays
 * ordinary elements out again from those rules, fonts included). The other children of each
 * ancestor stay as empty shells, so sibling selectors and their own sizes still apply; only their
 * contents are skipped. A shell left without its contents can be narrower than it was, so
 * `prepareHtml2CanvasClone` keeps the captured element at its live width. `ignore`, a caller's own
 * predicate, still applies.
 */
export declare function html2canvasCaptureScope(captured: Element, ignore?: (node: Element) => boolean): (node: Element) => boolean;
/**
 * Keep the cloned capture at the live element's layout width. Scoped by `html2canvasCaptureScope`,
 * its ancestors' other children are empty shells, which could narrow a column it takes its width
 * from. Only the width: a fixed height would change how percentage heights inside an auto-height
 * element resolve. The offset width is the layout box, before any transform.
 */
export declare function pinCapturedSize(original: HTMLElement, clonedEl: HTMLElement): void;
//# sourceMappingURL=html2canvas-clone.d.ts.map