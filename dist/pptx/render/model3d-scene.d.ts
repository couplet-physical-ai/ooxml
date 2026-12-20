/**
 * Vanilla three.js GLTF/GLB model scene controller (framework-agnostic).
 *
 * Mounts an interactive 3D model into a caller-provided container element:
 * dynamically imports `three` plus its `GLTFLoader` and `OrbitControls` addons,
 * builds a scene (perspective camera, lights), auto-centres and fits the model
 * to the view via a `Box3`, renders with a RAF loop, and exposes `resize()` /
 * `dispose()` for deterministic teardown of GPU resources.
 *
 * `three` is an OPTIONAL peer dependency: every import is dynamic and guarded.
 * When `three` is not installed, {@link mountModel3D} resolves to a sentinel
 * handle ({@link THREE_UNAVAILABLE}) so the caller can fall back to a poster.
 * No framework imports - the React, Vue, and Angular bindings can all mount it.
 */
import type { Model3DSceneData } from 'ooxml-core/pptx';
/** Default MIME for GLB binaries when the element omits `modelMimeType`. */
export declare const DEFAULT_MODEL_MIME = "model/gltf-binary";
/**
 * Convert a base64 `modelData` data URL to a blob (object) URL the GLTF
 * loader can fetch. Returns `undefined` for missing / non-base64 data URLs.
 *
 * Vue's `useModel3dScene` (`modelDataToBlobUrl`), Svelte's `render/
 * model3d-view.ts`, and Vanilla's `render/elements/model3d.ts` each carried a
 * byte-identical copy of this, built on core's `parseDataUrlToBytes`; this is
 * the one copy. (React's own `Model3DRenderer.tsx` hand-decodes base64 itself
 * rather than calling core's `parseDataUrlToBytes` and infers its MIME from
 * the data URL instead of accepting a `mimeType` parameter - a behavioural
 * difference for the binding wave to reconcile when repointing.)
 */
export declare function modelDataToBlobUrl(dataUrl: string | undefined, mimeType: string | undefined): string | undefined;
/** Options for {@link mountModel3D}. */
export interface Model3DSceneOptions {
    /** Initial CSS-pixel width of the view. */
    width: number;
    /** Initial CSS-pixel height of the view. */
    height: number;
    /** Enable OrbitControls (rotate + zoom, no pan). Default `true`. */
    interactive?: boolean;
    /** Solid background colour `#rrggbb`; omit for a transparent canvas. */
    background?: string;
    /** Device pixel-ratio cap. Default `2`. */
    maxPixelRatio?: number;
    /** Authored camera/transform/lights; omit for the default framing. */
    scene?: Model3DSceneData;
}
/** Imperative handle to a mounted 3D model view. */
export interface Model3DHandle {
    /** Whether the model mounted (false = `three` missing / load failed). */
    readonly ok: boolean;
    /** Resize the renderer + camera to new CSS-pixel dimensions. */
    resize: (width: number, height: number) => void;
    /** Toggle interactive orbit controls at runtime. */
    setInteractive: (on: boolean) => void;
    /** Tear down the renderer, controls, loaded model, and GPU resources. */
    dispose: () => void;
}
/**
 * Sentinel handle returned when `three` is unavailable or the model fails to
 * load. All methods are no-ops; `ok` is `false` so callers can show a poster.
 */
export declare const THREE_UNAVAILABLE: Model3DHandle;
/**
 * Mount an interactive GLTF/GLB model into `container` and start rendering.
 *
 * Resolves to {@link THREE_UNAVAILABLE} (a no-op handle with `ok === false`)
 * when `three` or its addons cannot be loaded, or when the model fails to parse.
 */
export declare function mountModel3D(container: HTMLElement, modelUrl: string, options: Model3DSceneOptions): Promise<Model3DHandle>;
//# sourceMappingURL=model3d-scene.d.ts.map