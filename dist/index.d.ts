export * from './base.js';
export * from './controls.js';
export * from './glyph.js';
export * from './icons.js';
export * from './embedding/index.js';
export * from './ribbon/add-in-tabs.js';
export { defineOfficeAddInsDialog } from './ribbon/add-in-dialog.js';
export { setOfficeAddInRuntime, type OfficeAddInRuntime, type OfficeAddInSelection, } from './ribbon/add-in-runtime-settings.js';
export { connectOfficeAddIn, type OfficeAddInResult } from './ribbon/add-in-client.js';
export { setOfficeAddInPreferences, type OfficeAddInPreferences, } from './ribbon/add-in-preferences.js';
export { setOfficeAddInCatalog, setOfficeAddInMarketplaceResolver, setOfficeAddInStorefront, type OfficeAddInCatalogEntry, type OfficeAddInMarketplaceResolver, type OfficeAddInOffer, type OfficeAddInStorefront, } from './ribbon/add-in-settings.js';
export * from './presence.js';
export * from './smartart.js';
export * from './teams/index.js';
export * from './theme.js';
export * from './recovery-scheduler.js';
export { CONTRACT_REVISION, type Definer } from './registry.js';
/** Every ooxml-ui tag this package defines, in registration order. */
export declare const OFFICE_UI_TAGS: readonly ["office-ui-icon", "office-ui-button", "office-ui-checkbox", "office-ui-switch", "office-ui-select", "office-ui-ribbon-group", "office-ui-ribbon-stack", "office-ui-menu-item", "office-ui-menu-button", "office-ui-menu-separator", "office-ui-context-menu", "office-ui-command-search", "office-ui-toolbar", "office-ui-dialog", "office-ui-status-bar", "office-ui-status-item", "office-ui-zoom-slider", "office-ui-tab-strip", "office-ui-task-pane", "office-ui-format-section", "office-ui-options-dialog", "office-ui-account", "office-ui-ribbon", "office-ui-ribbon-actions", "office-ui-find-bar", "office-ui-ruler", "office-ui-backstage", "office-ui-cloud-files", "office-ui-open-places", "office-ui-connected-services", "office-ui-print-preview", "office-ui-radio", "office-ui-search", "office-ui-ribbon-toggle", "office-ui-dialog-footer", "office-ui-toasts", "office-ui-read-only-banner", "office-ui-signature-status", "office-ui-message-bar", "office-ui-paste-options", "office-ui-title-bar", "office-ui-ribbon-section", "office-ui-gallery", "office-ui-comments-pane", "office-ui-chart-format-pane", "office-ui-symbol-picker", "office-ui-color-grid", "office-ui-color-custom", "office-ui-chart-picker", "office-ui-chart-data-sheet", "office-ui-progress-dialog", "office-ui-message-dialog", "office-ui-share-dialog", "office-ui-presence", "office-ui-smartart", "office-ui-smartart-picker", "office-ui-smartart-text-pane", "office-ui-avatar", "office-ui-app-rail", "office-ui-activity-feed", "office-ui-channel-list", "office-ui-chat-list", "office-ui-chat-composer", "office-ui-prejoin", "office-ui-call-grid", "office-ui-call-controls", "office-ui-chat-sidebar", "office-ui-people-picker", "office-ui-calendar-view", "office-ui-calendar-agenda"];
/** The Draw tab's elements, defined on first use (see `registerInkElements`). */
export { registerInkElements } from './ink/register.js';
/**
 * The host's handwriting recognizer for Ink to Math in Word, Excel and PowerPoint and Word's Ink
 * Equation: set once, used by every product (see `PRIVACY.md`, "Ink to Math").
 */
export { inkMathRecognizer, onInkMathRecognizerChange, setInkMathRecognizer, type InkMathRecognizer, type InkMathStrokes, } from './ink/math-recognizer.js';
/**
 * Install the theme tokens and define every element. Idempotent and safe to call from every
 * viewer binding; a no-op where there is no DOM (SSR).
 */
export declare function registerOfficeUi(options?: {
    theme?: boolean;
}): void;
