import type { EditorCore } from './editor-core.js';
/** The verified signature that signs the line `id`, if any. */
export declare function signingOf(core: EditorCore, id: string): import("ooxml-core/opc/signature").SignatureEntry | undefined;
/**
 * The signer's name or picture over a signed line, with "Digitally signed by" and the date, as
 * Word draws a signed signature line. Undefined for a line no verified signature signs.
 */
export declare function signedLineOverlay(core: EditorCore, json: string): HTMLElement | undefined;
/**
 * Double-click on a signature line (or Insert > Signature Line > Sign): the Sign dialog, which
 * needs the host's `documentSigner`. A signed line shows who signed it instead.
 */
export declare function openSignDialog(core: EditorCore, json?: string): Promise<void>;
