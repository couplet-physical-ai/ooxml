import type { BasicDocumentKind } from 'ooxml-core/vba';
import { type BasicVbaProject } from 'ooxml-core/vba/run';
import type { VbaUiStrings } from '../strings/index.js';
export type BasicBytes = () => Uint8Array | ArrayBuffer | Promise<Uint8Array | ArrayBuffer>;
/** Keep one immutable package snapshot per document. Disposing the session
 * also invalidates any outstanding catalog read or source inspection. */
export declare class BasicSelection {
    #private;
    readonly kind: BasicDocumentKind;
    readonly source: BasicBytes;
    project?: BasicVbaProject;
    constructor(kind: BasicDocumentKind, source: BasicBytes);
    open(host: HTMLElement | ShadowRoot, locale: string, strings: VbaUiStrings, notice: (message: string) => void, picked: (project: BasicVbaProject) => void): Promise<void>;
    /** Save As is independent of the running project. Each new copy starts
     * with an empty selection, even if the user previously enabled modules. */
    copy(host: HTMLElement | ShadowRoot, locale: string, strings: VbaUiStrings, notice: (message: string) => void): Promise<false | {
        basicModules?: {
            source: Uint8Array;
            modules: readonly Required<import("ooxml-core/vba/run").BasicModuleSelection>[];
        };
    } | undefined>;
    dispose(): void;
}
