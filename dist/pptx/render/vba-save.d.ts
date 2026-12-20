import type { DeckSaveOptions } from 'ooxml-core/pptx/editor/render/deck-save-encryption';
import type { PptxSaveFormat } from 'ooxml-core/pptx';
type MacroProject = {
    readonly macroEnabled: boolean;
    readonly format?: PptxSaveFormat | undefined;
    readonly untrusted?: boolean;
    readonly copyOnly?: boolean;
    readonly hasProject?: boolean;
    readonly revision?: object;
    prepareSave(macroEnabled: boolean, recovery: boolean, extension: string): Promise<Uint8Array | {
        vbaProject: Uint8Array;
        vbaBindings: NonNullable<DeckSaveOptions['vbaBindings']>;
    } | undefined>;
};
export declare const presentationProjects: WeakMap<object, MacroProject>;
export declare const presentationOutputFormats: WeakMap<Uint8Array<ArrayBufferLike>, PptxSaveFormat>;
/** A macro-free export of a deck with VBA must leave the editable original open. */
export declare const presentationCopies: WeakSet<Uint8Array<ArrayBufferLike>>;
/** VBA edits do not replace slides. Include this identity alongside slide sources in snapshots. */
export declare function presentationVbaRevision(handler: object | null | undefined): object | undefined;
export declare function presentationMacroSave(handler: object, options: DeckSaveOptions | undefined, recovery: boolean): Promise<DeckSaveOptions | undefined>;
export {};
//# sourceMappingURL=vba-save.d.ts.map