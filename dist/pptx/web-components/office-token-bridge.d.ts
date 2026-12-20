/**
 * The `pptx-ui-*` tags implemented by `ooxml-ui` (see `office-aliases.ts`). Their shadow CSS reads
 * only `--office-*` tokens; this bridge feeds those from the viewer's `--pptx-*` theme and control
 * tokens. It is declared on the hosts themselves because pptx colours resolve where they are read
 * (the `--pptx-*` theme lives on the viewer root, not `:root`), so a viewer theme, a title-bar
 * override of `--pptx-switch-*` or any host override keeps working unchanged.
 */
export declare const OFFICE_ALIAS_TAGS: readonly ['pptx-ui-checkbox', 'pptx-ui-switch', 'pptx-ui-radio', 'pptx-ui-search', 'pptx-ui-open-places', 'pptx-ui-connected-services', 'pptx-ui-color-grid', 'pptx-ui-chart-data-sheet', 'pptx-ui-select', 'pptx-ui-ribbon-toggle', 'pptx-ui-dialog-footer', 'pptx-ui-compat-toasts', 'pptx-ui-read-only-banner', 'pptx-ui-external-content-bar', 'pptx-ui-export-progress', 'pptx-ui-paste-options', 'pptx-ui-ribbon-command', 'pptx-ui-ribbon-group', 'pptx-ui-context-menu', 'pptx-ui-title-bar', 'pptx-ui-status-bar', 'pptx-ui-ribbon-gallery', 'pptx-ui-ribbon-actions', 'pptx-ui-ribbon-tabs', 'pptx-ui-options-dialog', 'pptx-ui-smartart-text-pane', 'pptx-ui-format-section'];
/**
 * The bridge for one alias, as `:host` rules in its own shadow root. It must travel with the
 * element: controls rendered inside another shadow root (the title bar's search and AutoSave
 * switch) never see document styles.
 */
export declare function bridgeCss(tag: (typeof OFFICE_ALIAS_TAGS)[number]): string;
/**
 * Document-level rules for alias hosts. The token mapping itself lives in each element
 * (`bridgeCss`); this keeps utility classes a binding puts on a select host from drawing a box.
 */
export declare const OFFICE_TOKEN_BRIDGE = "\n/* Bindings put utility classes on the host; only the shadow trigger draws a box. */\npptx-ui-select { border: 0 !important; padding: 0 !important; background: transparent !important; box-shadow: none !important; }\n";
//# sourceMappingURL=office-token-bridge.d.ts.map