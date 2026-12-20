import { GLB_MIME } from 'ooxml-core/drawingml';
import { type EmbeddableOfficePackage } from 'ooxml-core/opc';
type LocalObjectKind = 'model3d' | 'object';
interface LocalObjectFile {
    name: string;
    bytes: ArrayBuffer;
    /** A PNG icon for use in the product and as an unsupported-renderer fallback. */
    preview: string;
}
export type LocalModelObject = LocalObjectFile & ({
    kind: 'model3d';
    mime: typeof GLB_MIME;
} | {
    kind: 'object';
    format: EmbeddableOfficePackage;
});
interface LocalObjectLabels {
    heading: string;
    browse: string;
    close: string;
    cancel: string;
    insert: string;
    error: string;
}
/** Pick local files without fetching their contents or accepting external model resources. */
export declare function pickLocalModelObject(host: HTMLElement | ShadowRoot, kind: LocalObjectKind, labels: LocalObjectLabels, maxBytes?: number): Promise<LocalModelObject | undefined>;
export declare function localObjectIconBytes(item: LocalModelObject): Uint8Array;
export {};
