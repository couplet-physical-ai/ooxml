import type { VisioMasterFormat, VisioShape } from 'ooxml-core/visio';
type Translate = (text: string) => string;
export declare function askMasterEdit(pane: HTMLElement, root: VisioShape, t: Translate, note?: string): Promise<{
    shapeId: string;
    format: VisioMasterFormat;
} | undefined>;
/**
 * Edit Master: the master shape's default text, size, fill, line and text formatting in one
 * dialog. Resolves with only what the user changed (nothing changed resolves with `{}`), or
 * `undefined` when the dialog is cancelled. `note` is shown under the fields.
 */
export declare function askMasterFormat(pane: HTMLElement, shape: VisioShape, t: Translate, note?: string, member?: boolean): Promise<VisioMasterFormat | undefined>;
export {};
