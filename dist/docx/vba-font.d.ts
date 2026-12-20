import type { Mark, Node as ProseMirrorNode } from 'prosemirror-model';
import type { EditorView } from 'prosemirror-view';
import { type wordVbaHost } from 'ooxml-core/vba/run';
import type { bodyStory } from './vba-story.js';
type Port = Required<Pick<Parameters<typeof wordVbaHost>[0], 'font' | 'formatFont' | 'writerCaret'>> & {
    insertionMarks: (doc: ProseMirrorNode, pos: number) => readonly Mark[];
};
type Body = ReturnType<typeof bodyStory>;
export declare function documentFont(live: () => EditorView, writable: () => EditorView, story: (doc: ProseMirrorNode) => Body, guard: (doc: ProseMirrorNode, from: number, to: number) => void): Port;
export {};
