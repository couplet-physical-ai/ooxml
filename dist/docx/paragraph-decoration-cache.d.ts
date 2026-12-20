import type { Node } from 'prosemirror-model';
import { Decoration } from 'prosemirror-view';
type Attributes = Parameters<typeof Decoration.inline>[2];
interface Descriptor {
    from: number;
    to: number;
    attrs: Attributes;
    spec: object | undefined;
    kind: 'inline' | 'node';
}
interface Entry {
    inputs: readonly unknown[];
    descriptors: Descriptor[];
    hasScale: boolean;
}
/** Store paragraph-local descriptors without mapping a separate tree through the whole document. */
export declare class ParagraphDecorationBuilder {
    readonly descriptors: Descriptor[];
    inline(from: number, to: number, attrs: Attributes, spec?: object): Decoration;
    node(from: number, to: number, attrs: Attributes, spec?: object): Decoration;
}
export declare class ParagraphDecorationCache {
    private entries;
    get(node: Node, inputs: readonly unknown[]): Entry | undefined;
    set(node: Node, inputs: readonly unknown[], builder: ParagraphDecorationBuilder, hasScale: boolean): Entry;
    place(value: Entry, start: number): Decoration[];
}
export {};
