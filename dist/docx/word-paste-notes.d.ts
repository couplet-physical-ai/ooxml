import { type Node } from 'prosemirror-model';
import type { DocumentModel } from 'ooxml-core/docx';
import { type NoteKind } from './note-commands.js';
/** Hold pasted stories separately until the body edit has actually accepted their references. */
export declare class PastedWordNotes {
    private readonly doc;
    private readonly owner;
    private readonly model;
    private readonly original;
    private readonly staged;
    constructor(doc: Node, owner: Document, model: DocumentModel);
    get size(): number;
    add(kind: NoteKind, normalizedHtml: string): {
        id: string;
        format: string;
    } | undefined;
    insertedParts(references: ReadonlySet<string>, styles: Set<string>): string | undefined;
}
