import type { DesignEdit, WordDesignScheme } from 'ooxml-core/docx';
import type { EditorCore } from './editor-core.js';
export declare const colorLabels: {
    lt1: "design.light1";
    dk1: "design.dark1";
    lt2: "design.light2";
    dk2: "design.dark2";
    accent1: "design.accent1";
    accent2: "design.accent2";
    accent3: "design.accent3";
    accent4: "design.accent4";
    accent5: "design.accent5";
    accent6: "design.accent6";
    hlink: "design.hyperlink";
    folHlink: "design.followedHyperlink";
};
type CustomMenu = 'colors' | 'fonts' | 'spacing';
export declare const customTitles: {
    colors: "design.customColors";
    fonts: "design.customFonts";
    spacing: "design.customSpacing";
};
export declare function openDesignDialog(core: EditorCore, anchor: HTMLButtonElement, kind: CustomMenu | 'default', apply: (edit?: DesignEdit) => void | boolean, existing?: {
    scheme: WordDesignScheme;
    remove: () => boolean;
}): void;
export {};
