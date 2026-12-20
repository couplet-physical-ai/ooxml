import type { VisioPageSetupTab } from './page-setup-action.js';
import { type VisioLocale } from './ribbon-locale.js';
export type SetupSelect = HTMLElement & {
    value: string;
    disabled: boolean;
    options: {
        value: string;
        label: string;
        disabled?: boolean;
    }[];
};
export type SetupDialog = HTMLElement & {
    open: boolean;
    show(): void;
    close(): void;
};
export type SetupButton = HTMLElement & {
    disabled: boolean;
};
export type SetupField = 'paper' | 'print-orientation' | 'size-mode' | 'width' | 'height' | 'scale-mode' | 'scale-page' | 'scale-drawing' | 'scale-unit' | 'type' | 'name' | 'jump-code' | 'jump-style' | 'jump-direction-x' | 'jump-direction-y' | 'jump-size-x' | 'jump-size-y' | 'line-separate' | 'line-spacing-x' | 'line-spacing-y' | 'back-page';
export type SetupControl = HTMLInputElement | SetupSelect;
export declare const SETUP_TABS: readonly [VisioPageSetupTab, string][];
export declare const UNIT_INCHES: Record<string, number>;
/** Static structure of Visio's Page Setup dialog; values are filled in as text and properties. */
export declare function createPageSetupDialog(doc: Document): {
    dialog: SetupDialog;
    fields: Map<SetupField, SetupControl>;
    error: HTMLParagraphElement;
    tabs: Map<VisioPageSetupTab, HTMLButtonElement>;
    panels: Map<VisioPageSetupTab, HTMLElement>;
    localizeRouting(locale: VisioLocale): void;
    ok: SetupButton;
    cancel: SetupButton;
};
