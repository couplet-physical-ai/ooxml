import type { VisioMasterFormat, VisioStencilEdit } from 'ooxml-core/visio';
import type { ViewerController } from './controller.js';
export declare function stencilDrawing(controller: ViewerController): {
    sourceAvailable: () => boolean;
    documentMaster: (id: string) => import("ooxml-core/visio").VisioMaster | undefined;
    captureMaster: (id: string) => VisioStencilEdit;
    /** Why Edit Master cannot change this Document Stencil master now, or undefined. */
    editMasterReason(id: string): string | undefined;
    /** Edit Master on a Document Stencil master: the master and the shapes inheriting it change. */
    editMaster(id: string, format: VisioMasterFormat, shapeId: string): Promise<void>;
    selectionReason: () => "Select one editable 2D shape in a drawing." | undefined;
    selection(name: string): VisioStencilEdit;
};
