import type { Node } from 'prosemirror-model';
import type { DecorationSet } from 'prosemirror-view';
/** Selection transactions retain the document and all formatting inputs. */
export declare class DecorationCache {
    private doc;
    private inputs;
    private value;
    get(doc: Node, inputs: readonly unknown[]): DecorationSet | undefined;
    /** The last set and its document when it was built from the same inputs, to update in place. */
    previous(inputs: readonly unknown[]): {
        doc: Node;
        value: DecorationSet;
    } | undefined;
    private sameInputs;
    set(doc: Node, inputs: readonly unknown[], value: DecorationSet): DecorationSet;
    clear(): void;
}
/** ProseMirror retains attribute objects across text-only edits. */
export declare class AttributeCache<T> {
    private entries;
    resolve(attributes: object, inputs: readonly unknown[], create: () => T): T;
}
