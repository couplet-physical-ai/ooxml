/**
 * What one assistant write changes, recorded against the deck it was computed
 * from so it can be replayed later on whatever the deck has become.
 *
 * Collections of objects with unique string ids (slides, elements, comments,
 * sections) are addressed by id, so an edit still lands on its target after
 * other slides or elements were added, removed or reordered. Everything else is
 * compared by value. A change conflicts when its target no longer holds the
 * value the change was made from.
 */
type Rec = Record<string, unknown>;
type Keyed = Rec & {
    id: string;
};
/** A property name, or the id of an item in a keyed collection. */
export type DeckPathStep = string | {
    id: string;
};
export type DeckPath = readonly DeckPathStep[];
export type DeckChange = {
    kind: 'set';
    path: DeckPath;
    before: unknown;
    after: unknown;
} | {
    kind: 'insert';
    path: DeckPath;
    item: Keyed;
    afterId: string | null;
    atEnd: boolean;
} | {
    kind: 'remove';
    path: DeckPath;
    item: Keyed;
} | {
    kind: 'order';
    path: DeckPath;
    before: string[];
    after: string[];
};
/** Deep equality over what a parsed deck holds. Derived keys are ignored. */
export declare function sameValue(a: unknown, b: unknown): boolean;
/** The changes that turn `before` into `after`. */
export declare function diffDeck(before: object, after: object): DeckChange[];
/** A readable location for messages: `slides/slide-1/elements/el-2/text`. */
export declare function describeDeckPath(path: DeckPath): string;
/** The first change that no longer fits `root`, or `undefined` when all of them apply. */
export declare function findDeckConflict(changes: readonly DeckChange[], root: object): DeckChange | undefined;
/** Replays `changes` on `root` in place. Check {@link findDeckConflict} first. */
export declare function applyDeckChanges(changes: readonly DeckChange[], root: object): void;
export {};
//# sourceMappingURL=deck-delta.d.ts.map