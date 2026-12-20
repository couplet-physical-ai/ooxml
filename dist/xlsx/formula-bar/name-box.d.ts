import type { EditorContext } from 'ooxml-core/xlsx/ui';
export interface NameBox {
    readonly root: HTMLElement;
    readonly input: HTMLInputElement;
    refresh(): void;
    destroy(): void;
}
/** Focus check that also works inside a shadow root. */
export declare const isFocused: (node: HTMLElement) => boolean;
export declare function createNameBox(ctx: EditorContext, doc: Document): NameBox;
