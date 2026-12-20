import { type VisioStencilEdit, type VisioStencilFile, type VisioStencilSave } from 'ooxml-core/visio';
export type StencilWorkerRequest = {
    type: 'read';
    source: Uint8Array;
} | {
    type: 'create';
} | {
    type: 'edit';
    source: Uint8Array;
    edit?: VisioStencilEdit;
};
export type StencilWorkerResponse = {
    type: 'read';
    value: VisioStencilFile;
} | {
    type: 'create';
    value: Uint8Array;
} | {
    type: 'edit';
    value: VisioStencilSave & {
        changed: boolean;
    };
} | {
    type: 'error';
    message: string;
};
export declare function processStencilRequest(request: StencilWorkerRequest): Promise<Exclude<StencilWorkerResponse, {
    type: 'error';
}>>;
