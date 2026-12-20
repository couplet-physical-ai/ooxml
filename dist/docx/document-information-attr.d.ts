import type { DocumentModel } from 'ooxml-core/docx';
/**
 * The document properties and package information, kept as a JSON document attribute
 * (`documentInformation`) so that removing them (File > Info > Inspect Document) is one undoable
 * step with the rest of the document.
 */
type DocumentInformation = Pick<DocumentModel, 'properties' | 'packageInformation'>;
export declare function documentInformationJson(model: DocumentModel): string;
/**
 * The fields the attribute holds, or undefined to keep the prior model's (a document built
 * without the attribute, such as one received from a collaboration room).
 */
export declare function readDocumentInformation(value: unknown): DocumentInformation | undefined;
/** The room shares the list XML. Each peer keeps the part path in its own source package. */
export declare function withBibliographySources<T extends Partial<DocumentModel>>(model: T, xml: unknown, localPart: string | undefined): T;
export {};
