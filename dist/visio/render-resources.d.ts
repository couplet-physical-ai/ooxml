import type { VisioImage } from 'ooxml-core/visio';
/** One reference per shared core image resource, with explicit per-render disposal. */
export declare class RenderResources {
    #private;
    private readonly definitions?;
    constructor(definitions?: SVGDefsElement | undefined);
    get portable(): boolean;
    /** Deduplicate identical `<marker>` definitions within a single page render pass. */
    cachedMarker(key: string): string | undefined;
    rememberMarker(key: string, id: string): void;
    /** Deduplicate identical `objectBoundingBox` gradients within a single page render pass. */
    cachedGradient(key: string): string | undefined;
    rememberGradient(key: string, paintUrl: string): void;
    imageUrl(image: VisioImage): string;
    dispose(): void;
}
