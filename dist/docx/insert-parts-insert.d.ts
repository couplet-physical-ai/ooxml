import { type SignatureLineSpec, type WebVideoSpec } from 'ooxml-core/docx';
import type { EditorView } from 'prosemirror-view';
/** Stores generated picture bytes as a new media part and returns its part name. */
export type StageGenerated = (bytes: Uint8Array, contentType: string) => string;
/** Insert > Signature Line: the VML signature line with its picture, at the selection. */
export declare function insertSignatureLine(view: EditorView, spec: SignatureLineSpec, stage: StageGenerated, altText?: string): boolean;
/** Insert > Online Video: the poster picture carrying the embed, at the selection. */
export declare function insertWebVideo(view: EditorView, spec: WebVideoSpec, stage: StageGenerated, altText?: string): boolean;
