import { type ReviewDisplayMode, type Block, type DocumentModel } from 'ooxml-core/docx';
import { DOMSerializer } from 'prosemirror-model';
/** Read-only story previews resolve styles for display without changing the source runs. */
export declare function stylePreviewRuns(element: HTMLElement, block: Block, model: DocumentModel, serializer: DOMSerializer, mode?: ReviewDisplayMode): void;
