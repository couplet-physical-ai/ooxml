/** Docking options for a pane that becomes a phone bottom sheet. */
export interface EditorDockOptions {
    /**
     * On narrow screens, end the sheet at the top of the phone bottom bar
     * (`pptx-ui-mobile-bar`) and stack it at the phone sheets' z-index (69, under
     * the bar's 70), as every binding's phone sheets do.
     */
    phoneSheet?: boolean;
}
/** The phone sheets' stacking level: above the canvas overlays, below the bottom bar. */
export declare const PHONE_SHEET_Z_INDEX = "69";
/** The same editor-body anchor works even when a native adapter lives in the ribbon. */
export declare function attachThemeEditorDock(host: HTMLElement, options?: EditorDockOptions): () => void;
//# sourceMappingURL=theme-editor-dock.d.ts.map