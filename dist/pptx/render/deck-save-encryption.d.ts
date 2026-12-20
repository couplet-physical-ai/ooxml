import type { DeckSaveIntent, DeckSaveOptions, DeckSaveSerializer } from 'ooxml-core/pptx/editor/render/deck-save-encryption';
import type { PptxHandler, PptxSlide } from 'ooxml-core/pptx';
export { planDeckSave, recoverySnapshotIntent, isEncryptedDeckBytes, } from 'ooxml-core/pptx/editor/render/deck-save-encryption';
export type { DeckSaveSerializer, DeckSaveOptions, DeckSavePurpose, DeckSaveIntent, DeckSavePlan, } from 'ooxml-core/pptx/editor/render/deck-save-encryption';
/**
 * The core's `saveDeckWithPassword` (the shared `planDeckSave` decision: a captured password means
 * `saveEncrypted`, never `save`), once every theme part write queued on `serializer` has landed.
 * Every binding's save, export, autosave and recovery snapshot comes through here, so none of them
 * can write a theme an undo or a Design gallery pick is still replacing (`render/theme-history`).
 */
export declare function saveDeckWithPassword(serializer: DeckSaveSerializer & Partial<Pick<PptxHandler, 'getPresentationFormat' | 'getPresentationRevision' | 'getVbaDescriptor' | 'requiresPresentationCopy' | 'getCompatibilityWarnings'>>, slides: PptxSlide[], options: DeckSaveOptions | undefined, intent: DeckSaveIntent | string | null | undefined): Promise<Uint8Array>;
//# sourceMappingURL=deck-save-encryption.d.ts.map