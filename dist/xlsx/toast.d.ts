/** Short notices in the editor's corner (save compatibility, command failures). */
export type ToastKind = 'info' | 'warning' | 'error';
export interface Toaster {
    readonly element: HTMLElement;
    show(message: string, kind?: ToastKind, timeoutMs?: number): void;
    clear(): void;
}
export declare function createToaster(doc: Document, closeLabel: () => string): Toaster;
