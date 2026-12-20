/** Annotate the ribbon for KeyTips. Labels and ids are static application strings. */
export declare function applyKeyTips(toolbar: HTMLElement): void;
/**
 * Annotate one panel's controls for KeyTips; a panel built on first show gets them then. The
 * generated codes come from the English labels, so this runs before the panel is translated.
 */
export declare function applyPanelKeyTips(panel: HTMLElement): void;
