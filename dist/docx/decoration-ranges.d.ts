import type { Decoration, DecorationSet } from 'prosemirror-view';
/** The decorations of `set` lying wholly inside `from`..`to` (`find` also returns those touching it). */
export declare function decorationsWithin(set: DecorationSet, from: number, to: number): Decoration[];
