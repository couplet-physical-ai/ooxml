import type { DisplayRegion } from './display-clipping.js';
import type { previewDisplay } from './display-capture.js';
export declare function cropDisplayStream(preview: Awaited<ReturnType<typeof previewDisplay>>, source: MediaStream, region: DisplayRegion): {
    stream: MediaStream;
    release: () => void;
};
