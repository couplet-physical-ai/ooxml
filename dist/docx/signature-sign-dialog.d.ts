import { type SignatureLineSpec } from 'ooxml-core/docx';
import type { EditorCore } from './editor-core.js';
/**
 * Word's Sign dialog: the signer types a name or chooses a picture, adds comments where the line
 * allows them, and signs with the host's certificate. The document is saved, signed as a whole
 * (an XML digital signature naming this line) and reopened signed and read-only, as Word does.
 */
export declare function createSignDialog(core: EditorCore, requested?: SignatureLineSpec): void;
