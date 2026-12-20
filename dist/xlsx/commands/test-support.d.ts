import { type Workbook } from 'ooxml-core/xlsx';
import type { EditorContext, GridController } from 'ooxml-core/xlsx/ui';
export interface TestContext extends EditorContext {
    select(ref: string): void;
    toasts: {
        message: string;
        kind?: string;
    }[];
    events: {
        type: string;
        detail: unknown;
    }[];
    setReadOnly(value: boolean): void;
}
export declare function createTestContext(workbook?: Workbook, options?: {
    grid?: Partial<GridController>;
    dom?: boolean;
    validateReplace?: boolean;
}): TestContext;
/** The open dialog element by `data-dialog` name. */
export declare function dialogEl(ctx: EditorContext, name: string): HTMLElement;
/** Waits for the first paint of a dialog opened through a lazy registry entry. */
export declare function waitForDialog(ctx: EditorContext, name: string): Promise<HTMLElement>;
export declare function clickButton(root: HTMLElement, label: string): void;
export declare function inputByLabel<T extends HTMLElement = HTMLInputElement>(root: HTMLElement, label: string): T;
export declare function setValue(el: HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement, value: string): void;
export declare function pressKey(el: HTMLElement, key: string): void;
export declare const tick: () => Promise<void>;
