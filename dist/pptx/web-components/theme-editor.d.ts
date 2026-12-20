import type { PptxTheme } from 'ooxml-core/pptx';
import type { ThemeEditorEdit, ThemeEditorLabels } from '../render/index.js';
export interface PptxUiThemeEditorElement extends HTMLElement {
    theme: PptxTheme | undefined;
    labels: ThemeEditorLabels;
    disabled: boolean;
}
export type ThemeEditorApplyEvent = CustomEvent<ThemeEditorEdit>;
declare global {
    interface HTMLElementTagNameMap {
        'pptx-ui-theme-editor': PptxUiThemeEditorElement;
    }
}
/** Shared draft and view; document mutation/history/persistence belong to the host. */
export declare function definePptxThemeEditor(registry: CustomElementRegistry): void;
//# sourceMappingURL=theme-editor.d.ts.map