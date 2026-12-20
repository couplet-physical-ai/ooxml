import type { Node as ProseMirrorNode } from 'prosemirror-model';
import type { EditorView } from 'prosemirror-view';
import { type DocumentModel } from 'ooxml-core/docx';
import { type wordVbaHost } from 'ooxml-core/vba/run';
import type { bodyStory } from './vba-story.js';
type Port = Required<Pick<Parameters<typeof wordVbaHost>[0], 'paragraphFormat' | 'formatParagraph'>>;
type Body = ReturnType<typeof bodyStory>;
export declare function documentParagraphFormat(live: () => EditorView, writable: () => EditorView, story: (doc: ProseMirrorNode) => Body, model: () => DocumentModel, guard: (doc: ProseMirrorNode, from: number, to: number) => void): Port;
export {};
