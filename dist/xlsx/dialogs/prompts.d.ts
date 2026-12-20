import type { EditorContext } from 'ooxml-core/xlsx/ui';
export interface ConfirmProps {
    heading: string;
    message: string;
    okLabel?: string;
    vars?: Record<string, string | number>;
}
/** Resolves true when confirmed. */
export declare function confirmDialog(ctx: EditorContext, props: ConfirmProps): Promise<boolean | undefined>;
export interface TextPromptProps {
    name: string;
    heading: string;
    label: string;
    value: string;
    note?: string;
    multiline?: boolean;
    /** Returns an English error message, or undefined when the text is acceptable. */
    validate?(value: string): string | undefined;
    apply(value: string): void;
}
export declare function textPrompt(ctx: EditorContext, props: TextPromptProps): Promise<string | undefined>;
export interface NumberPromptProps {
    name: string;
    heading: string;
    label: string;
    value: number;
    min: number;
    max: number;
    step?: number;
    apply(value: number): void;
}
export declare function numberPrompt(ctx: EditorContext, props: NumberPromptProps): Promise<number | undefined>;
export interface PickProps {
    name: string;
    heading: string;
    label: string;
    items: ReadonlyArray<readonly [value: string, label: string]>;
    okLabel?: string;
    apply(value: string): void;
}
/** A list picker (Unhide sheet, Paste Name). */
export declare function pickDialog(ctx: EditorContext, props: PickProps): Promise<string | undefined>;
