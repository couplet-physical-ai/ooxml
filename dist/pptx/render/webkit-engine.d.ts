/**
 * Engine detection for the WebKit workarounds in export and print. Feature detection cannot tell
 * these behaviours apart (iOS prints the parent page for an iframe's `print()`, decodes images
 * inside an SVG image lazily, and caps canvas area), so the user agent is read, and only to pick a
 * workaround that is harmless elsewhere.
 */
/** The `navigator` fields the detection reads, injectable for tests. */
export interface WebKitEnvironment {
    userAgent?: string;
    maxTouchPoints?: number;
}
/** Whether the browser is iOS or iPadOS WebKit (every browser there, Safari or not). */
export declare function isIosWebKit(env: WebKitEnvironment | undefined): boolean;
/** Whether the page runs on WebKit: Safari on macOS, or any browser on iOS and iPadOS. */
export declare function isWebKitEngine(env: WebKitEnvironment | undefined): boolean;
/** `globalThis.navigator`, or `undefined` outside a browser. */
export declare function currentWebKitEnvironment(): WebKitEnvironment | undefined;
//# sourceMappingURL=webkit-engine.d.ts.map