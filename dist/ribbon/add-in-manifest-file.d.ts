import { type AddInReadOptions } from 'ooxml-core/automation/add-ins';
export { readLocalAddIn } from 'ooxml-core/automation/add-ins';
export declare function readAddInInput(input: File | Uint8Array | ArrayBuffer, options: AddInReadOptions): Promise<{
    bytes: Uint8Array<ArrayBufferLike>;
    addIn: import("ooxml-core/automation/add-ins").LocalAddIn;
}>;
export declare function addInError(error: unknown): string;
