import type { EditorContext } from 'ooxml-core/xlsx/ui';
export interface RenameHandle {
    input: HTMLInputElement;
    /** Commits; false when the name was rejected (the input stays open). */
    commit(): boolean;
    cancel(): void;
}
export declare function startRename(ctx: EditorContext, tab: HTMLElement, index: number, done: (renamed: boolean) => void): RenameHandle | undefined;
