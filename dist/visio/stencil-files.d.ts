import type { VisioMaster } from 'ooxml-core/visio';
import type { Master, Stencil } from './stencil-catalog.js';
export declare const MY_SHAPES_ID = "my-shapes";
export declare const MY_SHAPES_NAME = "My Shapes";
export declare const MAX_STENCIL_BYTES: number;
export declare class StencilFileError extends Error {
    readonly fileName: string;
    constructor(fileName: string, message: string);
}
export declare function stencilErrorMessage(error: unknown, t: (text: string) => string): string;
export interface FileMaster {
    bytes: Uint8Array;
    master: VisioMaster;
    listed: Master;
}
export interface OpenStencil extends Stencil {
    bytes: Uint8Array;
    editable: boolean;
}
export declare class StencilFiles {
    #private;
    get opened(): readonly OpenStencil[];
    fileMaster(id: string): FileMaster | undefined;
    get(id: string): OpenStencil | undefined;
    close(id: string): void;
    open(name: string, bytes: Uint8Array): Promise<OpenStencil>;
    canUndo(id: string): boolean;
    apply({ id, name, current, previous, bytes, }: {
        id: string;
        name: string;
        current: OpenStencil | undefined;
        previous: Uint8Array;
        bytes: Uint8Array;
    }): Promise<boolean>;
    undo(id: string): Promise<boolean>;
}
/** The stencil files of a Shapes window, created with the first request. */
export declare function stencilFiles(pane: HTMLElement): StencilFiles;
