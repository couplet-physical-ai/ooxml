/**
 * One shared WebGL context for every `<pptx-three-view>` on the page.
 *
 * Browsers cap live WebGL contexts at roughly 16 per page and silently kill
 * the oldest when a new one is created. Before this host, every 3D chart and
 * SmartArt graphic (on the slide AND in each thumbnail) created its own
 * `WebGLRenderer`, so a deck with more than a handful of them rendered a
 * blank main slide: its context was the one the thumbnails had evicted.
 *
 * Here a single offscreen `WebGLRenderer` draws each dirty view into the top
 * left of its own drawing buffer, and the pixels are copied straight onto
 * the view's own 2D `<canvas>` in the same task (so no
 * `preserveDrawingBuffer` is needed). Views render on demand only: a scene
 * asks for a frame when something changed, and only scenes that report
 * `isAnimating()` keep getting frames. A 2D canvas is also something every
 * export path (html2canvas, `toDataURL`) can read, which a WebGL canvas
 * without `preserveDrawingBuffer` is not.
 *
 * @module three-view/renderer-host
 */
import type * as THREE from 'three';
import type { ThreeModule } from './types.js';
/** Largest backing-store edge a single view is drawn at, in device pixels. */
export declare const MAX_VIEW_PIXELS = 4096;
/** A view the host draws: its target canvas, its size, and how to draw it. */
export interface HostedView {
    /** The 2D canvas the view's pixels are copied onto. */
    readonly canvas: HTMLCanvasElement;
    /** Current backing size in device pixels. */
    pixelSize: () => {
        width: number;
        height: number;
    };
    /** Whether the view is currently worth drawing (connected and on screen). */
    isVisible: () => boolean;
    /** Draw the scene; the host has already set viewport, scissor and cleared. */
    draw: (renderer: THREE.WebGLRenderer) => void;
    /** `true` while the view wants continuous frames. */
    isAnimating: () => boolean;
}
/** The shared host's public surface. */
export interface ThreeRendererHost {
    /** `false` when WebGL could not be initialised at all (caller falls back to 2D). */
    readonly available: boolean;
    register: (view: HostedView) => void;
    unregister: (view: HostedView) => void;
    requestRender: (view: HostedView) => void;
    /** Draw every pending view immediately (tests, export). */
    flushNow: () => void;
    /** Draw one registered view immediately, even when it is off screen (export snapshots). */
    drawNow: (view: HostedView) => void;
}
/**
 * The page-wide renderer host, created on first use from the given `three`
 * module. Every later call returns the same host, whatever module it passes.
 */
export declare function getThreeRendererHost(three: ThreeModule): ThreeRendererHost;
/** Test hook: forget the shared host so the next call builds a fresh one. */
export declare function resetThreeRendererHostForTests(): void;
//# sourceMappingURL=renderer-host.d.ts.map