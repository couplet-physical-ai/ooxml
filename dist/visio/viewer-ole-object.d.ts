import { type VisioOleObject, type VisioShape } from 'ooxml-core/visio';
import type { ViewerController } from './controller.js';
/** The detail of the cancelable `file-command` event Open on an embedded document raises. */
export interface OpenEmbeddedDocumentDetail {
    command: 'openEmbeddedDocument';
    /** The owning drawing's package part, for hosts that support saving back. */
    path: string;
    fileName: string;
    bytes: Uint8Array;
}
/** The shape `id` when it holds a general embedded OLE object, looking inside groups. */
export declare function oleObjectShape(shapes: readonly VisioShape[], id: string): VisioShape | undefined;
/**
 * Open on an embedded object (double-click, or the shape menu): an embedded Word, Excel,
 * PowerPoint or Visio file is announced as the cancelable `file-command` event
 * `openEmbeddedDocument`, so a host such as the Office suite opens it in its own editor; when no
 * host takes it, it is downloaded. Any other object is refused with the reason. Opening reads the
 * current drawing and never changes it; the object stays embedded as it is.
 */
export declare function openOleObject(host: HTMLElement, controller: Pick<ViewerController, 'exportVsdx'>, object: VisioOleObject, announce: (message: string) => void): Promise<void>;
