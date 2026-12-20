import type { VisioPage } from 'ooxml-core/visio';
import { type VisioFieldCategory } from 'ooxml-core/visio/ui';
import type { ViewerController } from './controller.js';
type Dialog = HTMLElement & {
    open: boolean;
    show(): void;
    close(): void;
};
export interface TextInsertTarget {
    page: VisioPage;
    shapeId: string;
    /** The shape text editor when it holds the caret for this shape. */
    editor?: HTMLTextAreaElement;
}
/** Insert > Symbol and Insert > Field. Edits go through the controller; fields stay atomic. */
export declare class ViewerTextInsert {
    #private;
    private readonly controller;
    private readonly announce;
    readonly symbol: Dialog;
    readonly field: Dialog;
    constructor(root: ShadowRoot, controller: ViewerController, announce: (message: string) => void);
    open(kind: 'symbol' | 'field', target: TextInsertTarget): void;
    close(): void;
    /** Close when the drawing the dialog was opened for is replaced. */
    render(): void;
}
export type { VisioFieldCategory };
