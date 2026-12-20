import type { FontFormat, FontFormatState } from './font-format.js';
/** Word's Advanced character spacing controls. Untouched mixed values stay mixed. */
export declare function createFontAdvanced(mark: (...fields: Array<keyof FontFormat>) => void): {
    element: HTMLFieldSetElement;
    spacingKind: HTMLSelectElement;
    spacingBy: HTMLInputElement;
    reset(state: FontFormatState): void;
    valid(dirty: Set<keyof FontFormat>, reveal?: () => void): boolean;
    collect(dirty: Set<keyof FontFormat>): Partial<FontFormat>;
    previewStyle(size: number): {
        fontVariantLigatures: string;
        transform: string;
        letterSpacing: string;
        position: string;
        top: string;
        fontKerning: string;
    };
};
