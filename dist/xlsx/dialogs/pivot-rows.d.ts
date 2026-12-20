import type { EditorContext } from 'ooxml-core/xlsx/ui';
/** The third and following row fields (see `pivotFieldListControls`). */
export declare const pivotRowControls: (ctx: EditorContext, initial: readonly string[], changed: () => void, initialFields?: readonly string[]) => {
    host: HTMLDivElement;
    count: () => number;
    /** Offers these source fields to every chooser, keeping the ones still available. */
    load: (names: string[]) => void;
    /** Hides the whole group (and keeps its choices) while the second row field is empty. */
    enable: (enabled: boolean) => void;
    read: () => string[];
};
/** The second and following column fields (see `pivotFieldListControls`). */
export declare const pivotColumnControls: (ctx: EditorContext, initial: readonly string[], changed: () => void, initialFields?: readonly string[]) => {
    host: HTMLDivElement;
    count: () => number;
    /** Offers these source fields to every chooser, keeping the ones still available. */
    load: (names: string[]) => void;
    /** Hides the whole group (and keeps its choices) while the second row field is empty. */
    enable: (enabled: boolean) => void;
    read: () => string[];
};
