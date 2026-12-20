import type { EditorCore } from '../editor-core.js';
import { type ReferencesText } from './strings.js';
export declare function referencesDialog(core: EditorCore, title: ReferencesText): {
    t: (key: ReferencesText) => string;
    content: HTMLDivElement;
    text(label: ReferencesText, value?: string): HTMLInputElement;
    select<T extends string>(label: ReferencesText, options: readonly (readonly [T, string])[], value?: T): {
        input: HTMLSelectElement;
        value: () => T | undefined;
    };
    check(label: ReferencesText, checked?: boolean): HTMLInputElement;
    action(label: ReferencesText, apply: () => void, primary?: boolean): HTMLButtonElement;
    show(...buttons: HTMLElement[]): void;
};
export type ReferencesDialog = ReturnType<typeof referencesDialog>;
