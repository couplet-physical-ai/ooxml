import { type VisioTextDialogValues } from 'ooxml-core/visio/ui';
type Dialog = HTMLElement & {
    open: boolean;
    show(): void;
    close(): void;
};
type Button = HTMLElement & {
    disabled: boolean;
};
export type TextDialogTab = 'font' | 'character' | 'paragraph' | 'text-block' | 'tabs' | 'bullets';
/** Visio's Text dialog on the shared office-ui-dialog: tabs, typed fields and footer buttons. */
export declare function createTextDialog(root: ShadowRoot, press: (button: string) => void): {
    dialog: Dialog;
    error: HTMLParagraphElement;
    buttons: Map<string, Button>;
    select: (id: TextDialogTab, focus?: boolean) => void;
    /** Show values; fonts fill the Font list and an unknown current font is kept. */
    write(values: VisioTextDialogValues, fonts: readonly string[]): void;
    /** Read the fields over `base`; invalid numbers keep the base value. */
    read(base: VisioTextDialogValues): VisioTextDialogValues;
    busy(value: boolean): void;
};
export type TextDialogView = ReturnType<typeof createTextDialog>;
export {};
