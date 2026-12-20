import type { ThemeEditorEdit, ThemeEditorLabels } from '../render/index.js';
interface Actions {
    edit: (update: (draft: ThemeEditorEdit) => ThemeEditorEdit) => void;
    apply: () => void;
    reset: () => void;
    close: () => void;
}
/** Build once; repaint values without replacing focused controls. All labels are text. */
export declare function createThemeEditorView(root: ShadowRoot, actions: Actions): {
    focus: () => void;
    paint(draft: ThemeEditorEdit, labels: ThemeEditorLabels, disabled: boolean): void;
};
export {};
//# sourceMappingURL=theme-editor-view.d.ts.map