/**
 * EyeDropper colour sampler (framework-agnostic).
 *
 * Prefers the native browser EyeDropper API (Chrome 95+ / Edge 95+). For
 * browsers without it (Firefox, Safari) a DOM-sampling fallback reads the
 * colour under the pointer via `elementFromPoint` + `getComputedStyle`, so the
 * eyedropper still works everywhere. Shared by every binding; each re-exports
 * these symbols through a thin shim.
 */
/** A sampled colour, as hex plus its RGB channels. */
export interface EyedropperResult {
    hex: string;
    r: number;
    g: number;
    b: number;
}
/**
 * Returns true when the native EyeDropper API is available in this browser.
 * Guards against SSR / headless environments without `window`.
 */
export declare function eyedropperAvailable(): boolean;
/**
 * Open the native EyeDropper and return the picked sRGB hex colour string
 * (e.g. `"#a3b4c5"`), or `null` when the user cancels or the API is absent.
 */
export declare function openNativeEyeDropper(): Promise<string | null>;
/**
 * Sample the colour at a client-space point by inspecting the topmost element's
 * computed paint. Tries, in order: a real `<canvas>` pixel read (sharp for
 * rasterised content), then the element's `background-color`, SVG `fill`, and
 * finally text `color`. Returns `null` when nothing paintable is found.
 *
 * This is the DOM fallback used when the native EyeDropper API is unavailable;
 * it needs no canvas plumbing, so it works against the live slide DOM.
 */
export declare function sampleColorFromSlide(clientX: number, clientY: number): EyedropperResult | null;
/**
 * Run the eyedropper fallback: arm a one-shot pointer listener and resolve with
 * the hex colour of the next click (or `null` if the user presses Escape). Used
 * only when {@link eyedropperAvailable} is false. The caller is responsible for
 * any "armed" UI affordance; this just manages the listeners.
 */
export declare function pickColorByClickFallback(): Promise<string | null>;
//# sourceMappingURL=eyedropper.d.ts.map