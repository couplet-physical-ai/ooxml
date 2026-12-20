import type { VisioStencilEdit, VisioStencilFile, VisioStencilSave } from 'ooxml-core/visio';
export declare const readStencil: (source: Uint8Array) => Promise<VisioStencilFile>;
export declare const createStencil: () => Promise<Uint8Array<ArrayBufferLike>>;
export declare const editStencil: (source: Uint8Array, edit?: VisioStencilEdit) => Promise<VisioStencilSave & {
    changed: boolean;
}>;
