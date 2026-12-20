import type { Node } from 'prosemirror-model';
/** One case-sensitive, whole-word match per paragraph, outside any field. */
export declare function markAllPositions(doc: Node, selected: string): number[];
