import type { EditorView } from 'prosemirror-view';
export declare function openWordInkEquation(options: {
    /** The editor's shadow root (or element), where the dialog goes. */
    host: HTMLElement | ShadowRoot;
    view(): EditorView | undefined;
    locale(): string;
    heading: 'Ink Equation' | 'Ink to Math';
}): Promise<void>;
