/**
 * The fonts a Word document embeds (`w:embedRegular` and its siblings, `word/fonts/*.odttf`),
 * registered as browser `FontFace`s for as long as that document is open, so the editor measures
 * and draws with them as Word does on a machine without the family. The bytes come from the
 * package itself (de-obfuscated by `ooxml-core`), so nothing is requested from the network, and
 * the faces live in memory only: they are removed when the document is replaced or the editor
 * goes away, and are never written to storage.
 *
 * @module docx/embedded-fonts
 */
import { type DocumentModel } from 'ooxml-core/docx';
/** The part of a browser `FontFaceSet` the registration uses; injectable for tests. */
export interface EmbeddedFontSet {
    add(face: FontFace): unknown;
    delete(face: FontFace): unknown;
}
/**
 * One editor's embedded faces, registered through the same code as the host's `fonts` option
 * (`fonts/host-fonts.ts`). The load path lays the new document out itself, so the change is not
 * announced to the font set's listeners (which would lay the outgoing document out again).
 */
export declare class DocxEmbeddedFonts {
    #private;
    /** The families the open document embeds, so no webfont is requested for them. */
    families: readonly string[];
    /**
     * Replaces the faces of the previous document with those of `model`. Never rejects: a face
     * the browser cannot parse is skipped and its family falls back as before.
     */
    load(doc: Document | undefined, model: DocumentModel, target?: EmbeddedFontSet): Promise<readonly string[]>;
    /** Removes this editor's embedded faces from the font set. Idempotent. */
    dispose(): void;
}
