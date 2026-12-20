/**
 * The ooxml-ui design tokens: the single source of every colour, size, space, radius, type,
 * shadow, motion and layering value the controls use. Controls never write a literal; they read
 * `tok('--office-…')`, which expands to `var(--office-…, <default>)`, so a control renders
 * correctly with or without the installed theme and a host overrides any token on `:root` or on
 * any container. `THEME_CSS` (theme.ts) declares the literal defaults on `:root` plus dark and
 * forced-colours values. A token whose default reads another token (a derived token, such as the
 * component tokens and `--office-accent-ink`) is never declared there: it resolves where it is
 * read, so a container that overrides `--office-accent` also changes the accent text inside it.
 */
export declare const OFFICE_TOKENS: {
    readonly '--office-shadow-card': '0 1px 3px rgb(60 64 67 / 20%), 0 2px 6px rgb(60 64 67 / 8%)';
    readonly '--office-shadow-card-strong': '0 1px 3px rgb(60 64 67 / 30%), 0 4px 8px 3px rgb(60 64 67 / 15%)';
    readonly '--office-card-border': 'transparent';
    readonly '--office-radius-surface': '14px';
    readonly '--office-radius-toolbar': '12px';
    readonly '--office-radius-control': '7px';
    readonly '--office-workspace-gap': '12px';
    readonly '--office-side-pane-width': '320px';
    readonly '--office-pane-heading-height': '36px';
    readonly '--office-pane-field-height': '32px';
    readonly '--office-foreground': '#1f2937';
    readonly '--office-muted-foreground': '#6b7280';
    readonly '--office-background': '#ffffff';
    readonly '--office-surface': '#f3f4f6';
    readonly '--office-selected': '#e5e7eb';
    readonly '--office-border': '#d1d5db';
    /** Boundary of a form control (field, checkbox, switch): at least 3:1 against the background. */
    readonly '--office-control-border': '#8a8886';
    readonly '--office-accent': '#2563eb';
    readonly '--office-accent-foreground': '#ffffff';
    /**
     * The accent as text on the background or a selected fill: at least 4.5:1. It is the accent
     * itself in a light scheme and a lighter tint of it in a dark one (`color-scheme` decides).
     */
    readonly '--office-accent-ink': 'light-dark(var(--office-accent, #2563eb), color-mix(in srgb, var(--office-accent, #2563eb) 60%, #fff))';
    readonly '--office-ring': '#2563eb';
    /**
     * The focus ring on a control the accent fills (the ribbon's File tab, an accent button).
     * `--office-ring` is a shade of the accent, so over such a fill it is all but invisible; the
     * accent's own foreground is the colour that fill is already proven to contrast with.
     */
    readonly '--office-ring-on-accent': 'var(--office-accent-foreground, #ffffff)';
    readonly '--office-danger': '#b91c1c';
    readonly '--office-danger-foreground': '#ffffff';
    readonly '--office-warning': '#d97706';
    readonly '--office-warning-foreground': '#ffffff';
    readonly '--office-info': '#3b82f6';
    readonly '--office-popover': 'var(--office-background, #ffffff)';
    readonly '--office-popover-foreground': 'var(--office-foreground, #1f2937)';
    readonly '--office-overlay': 'rgb(0 0 0 / 40%)';
    readonly '--office-notice-background': '#fef3c7';
    readonly '--office-notice-foreground': '#78350f';
    readonly '--office-notice-border': 'rgb(180 83 9 / 30%)';
    readonly '--office-notice-accent': '#d97706';
    readonly '--office-keytip-background': '#ffffff';
    readonly '--office-keytip-foreground': '#1f1f1f';
    readonly '--office-keytip-border': '#8a8886';
    readonly '--office-highlight': '#dc2626';
    readonly '--office-paper': '#ffffff';
    /**
     * The scope's colour scheme as a value (`light` or `dark`), for chrome drawn inside a region that
     * pins its own `color-scheme` (a sheet's paper) to set the scheme the accent ink is read with.
     */
    readonly '--office-color-scheme': 'light';
    /** Hyperlink text on paper (the default Office theme's hyperlink colour). */
    readonly '--office-canvas-link': '#0563c1';
    /** Spreadsheet gridlines (Excel's default gridline colour). */
    readonly '--office-canvas-gridline': '#e1e1e1';
    readonly '--office-accent-hover': 'color-mix(in srgb, var(--office-accent, #2563eb) 85%, #000)';
    readonly '--office-font': 'system-ui, -apple-system, "Segoe UI", sans-serif';
    readonly '--office-font-size-3xs': '9px';
    readonly '--office-font-size-2xs': '10px';
    readonly '--office-font-size-xs': '11px';
    readonly '--office-font-size-sm': '12px';
    readonly '--office-font-size': '13px';
    readonly '--office-font-size-md': '14px';
    readonly '--office-font-size-lg': '15px';
    readonly '--office-font-size-xl': '18px';
    /** Smallest text size that keeps mobile browsers from zooming a focused field. */
    readonly '--office-font-size-touch': '16px';
    readonly '--office-font-weight-medium': '500';
    readonly '--office-font-weight-bold': '600';
    readonly '--office-line-height': '1.4';
    readonly '--office-line-height-tight': '1.2';
    readonly '--office-icon-stroke': '1.5';
    readonly '--office-space-px': '1px';
    readonly '--office-space-0': '2px';
    readonly '--office-space-1': '4px';
    readonly '--office-space-1-5': '6px';
    readonly '--office-space-2': '8px';
    readonly '--office-space-2-5': '10px';
    readonly '--office-space-3': '12px';
    readonly '--office-space-3-5': '14px';
    readonly '--office-space-4': '16px';
    readonly '--office-space-5': '20px';
    readonly '--office-space-6': '24px';
    readonly '--office-border-width': '1px';
    readonly '--office-border-width-thick': '2px';
    readonly '--office-radius-xs': '2px';
    readonly '--office-radius-sm': '3px';
    readonly '--office-radius': '4px';
    readonly '--office-radius-md': '6px';
    readonly '--office-radius-lg': '8px';
    readonly '--office-radius-full': '999px';
    readonly '--office-focus-width': '2px';
    readonly '--office-focus-offset': '2px';
    readonly '--office-target-size': '28px';
    readonly '--office-target-size-touch': '44px';
    /** Minimum pointer target on touch layouts. */
    readonly '--office-touch-target': '36px';
    readonly '--office-control-height': '24px';
    readonly '--office-control-height-md': '28px';
    readonly '--office-control-height-lg': '32px';
    readonly '--office-input-height': '26px';
    readonly '--office-control-height-xs': '22px';
    readonly '--office-icon-size-xs': '10px';
    readonly '--office-icon-size-sm': '12px';
    readonly '--office-icon-size': '14px';
    readonly '--office-icon-size-md': '16px';
    readonly '--office-icon-size-ml': '18px';
    readonly '--office-icon-size-lg': '20px';
    readonly '--office-shadow-sm': '0 1px 3px rgb(0 0 0 / 20%)';
    readonly '--office-shadow': '0 6px 20px rgb(0 0 0 / 18%)';
    readonly '--office-shadow-lg': '0 10px 25px rgb(0 0 0 / 20%)';
    readonly '--office-z-popover': '1100';
    readonly '--office-z-dialog': '1000';
    readonly '--office-z-backstage': '30';
    readonly '--office-duration-fast': '.12s';
    readonly '--office-duration': '.15s';
    readonly '--office-duration-spin': '.8s';
    readonly '--office-field-height': '28px';
    readonly '--office-field-height-lg': '40px';
    readonly '--office-field-radius': '5px';
    readonly '--office-field-border': 'var(--office-control-border, #8a8886)';
    readonly '--office-field-border-focus': 'var(--office-ring, #2563eb)';
    readonly '--office-field-background': 'var(--office-background, #ffffff)';
    readonly '--office-field-foreground': 'var(--office-foreground, #1f2937)';
    readonly '--office-field-placeholder': 'var(--office-muted-foreground, #6b7280)';
    readonly '--office-checkbox-size': '16px';
    readonly '--office-checkbox-size-touch': '22px';
    readonly '--office-checkbox-radius': '3px';
    readonly '--office-checkbox-border': 'var(--office-control-border, #8a8886)';
    readonly '--office-checkbox-background': 'var(--office-background, #ffffff)';
    readonly '--office-checkbox-accent': 'var(--office-accent, #2563eb)';
    readonly '--office-checkbox-accent-foreground': 'var(--office-accent-foreground, #ffffff)';
    readonly '--office-radio-dot-size': '8px';
    readonly '--office-radio-dot-size-touch': '12px';
    readonly '--office-switch-width': '32px';
    readonly '--office-switch-height': '18px';
    readonly '--office-switch-width-touch': '44px';
    readonly '--office-switch-height-touch': '24px';
    readonly '--office-switch-border-width': '1px';
    readonly '--office-switch-knob-size': '12px';
    readonly '--office-switch-knob-size-touch': '18px';
    readonly '--office-switch-knob-offset': '2px';
    readonly '--office-switch-border': 'var(--office-control-border, #8a8886)';
    readonly '--office-switch-track': 'var(--office-surface, #f3f4f6)';
    readonly '--office-switch-track-on': 'var(--office-accent, #2563eb)';
    readonly '--office-switch-thumb': 'var(--office-foreground, #1f2937)';
    readonly '--office-switch-thumb-on': 'var(--office-accent-foreground, #ffffff)';
    readonly '--office-ribbon-tab-height': '35px';
    readonly '--office-ribbon-contextual': 'var(--office-accent, #2563eb)';
    readonly '--office-ribbon-group-gap': '2px';
    readonly '--office-ribbon-group-height': '78px';
    readonly '--office-ribbon-group-padding': '4px 8px 2px';
    readonly '--office-ribbon-separator-inset': '0px';
    readonly '--office-ribbon-separator': 'color-mix(in srgb, var(--office-border, #d1d5db) 60%, transparent)';
    readonly '--office-ribbon-caption-size': '10px';
    readonly '--office-ribbon-caption-padding': '2px 0 0';
    readonly '--office-launcher-inset-end': '-6px';
    readonly '--office-launcher-inset-bottom': '-1px';
    readonly '--office-ribbon-compact-row-max': '36px';
    readonly '--office-ribbon-stack-max-height': '80px';
    readonly '--office-ribbon-collapse-x': '8px';
    readonly '--office-ribbon-collapse-y': '120px';
    readonly '--office-command-icon-color': 'currentColor';
    readonly '--office-command-large-height': '66px';
    readonly '--office-command-large-min-width': '48px';
    readonly '--office-command-large-max-width': '80px';
    readonly '--office-command-large-icon': '32px';
    readonly '--office-command-small-icon': '16px';
    readonly '--office-command-tall-height': '62px';
    readonly '--office-command-tall-min-width': '40px';
    readonly '--office-command-tall-icon': '30px';
    readonly '--office-command-active': 'color-mix(in srgb, var(--office-accent, #2563eb) 15%, transparent)';
    readonly '--office-collapsed-group-min-width': '56px';
    readonly '--office-collapsed-group-label-max': '72px';
    readonly '--office-ribbon-caption-line-height': '12px';
    readonly '--office-ribbon-row-height': '22px';
    readonly '--office-ribbon-file-min-width': '52px';
    readonly '--office-launcher-width': '16px';
    readonly '--office-launcher-height': '14px';
    readonly '--office-tab-indicator-width': '2.5px';
    readonly '--office-status-bar-height': '24px';
    readonly '--office-status-bar-separator-opacity': '1';
    readonly '--office-tab-height': '28px';
    readonly '--office-tab-max-width': '220px';
    readonly '--office-zoom-slider-width': '120px';
    readonly '--office-zoom-slider-min-width': '48px';
    readonly '--office-zoom-value-width': '40px';
    readonly '--office-dialog-width': 'auto';
    readonly '--office-dialog-max-width': 'min(640px, 100vw)';
    readonly '--office-dialog-max-height': '90vh';
    readonly '--office-dialog-min-width': 'min(320px, 100vw)';
    readonly '--office-dialog-button-min-width': '76px';
    readonly '--office-options-width': 'min(728px, 92vw)';
    readonly '--office-options-nav-width': '172px';
    readonly '--office-options-height': '510px';
    readonly '--office-options-chrome-height': '130px';
    readonly '--office-options-text-width': '180px';
    readonly '--office-options-row-height': '30px';
    readonly '--office-options-number-width': '112px';
    readonly '--office-options-check-size': '16px';
    readonly '--office-info-size': '15px';
    readonly '--office-selection-bar-width': '3px';
    readonly '--office-backstage-nav-width': '200px';
    readonly '--office-backstage-nav-background': 'var(--office-accent, #2563eb)';
    readonly '--office-backstage-nav-foreground': 'var(--office-accent-foreground, #ffffff)';
    readonly '--office-backstage-item-hover': 'rgb(0 0 0 / 22%)';
    readonly '--office-backstage-padding': '28px 40px';
    readonly '--office-backstage-back-size': '36px';
    readonly '--office-backstage-item-height': '38px';
    readonly '--office-menu-min-width': '180px';
    readonly '--office-menu-max-height': '60vh';
    readonly '--office-context-menu-min-width': '200px';
    readonly '--office-search-popup-min-width': '240px';
    readonly '--office-search-popup-max-height': '320px';
    readonly '--office-select-max-height': '240px';
    readonly '--office-select-background': 'var(--office-background, #ffffff)';
    readonly '--office-select-menu-min-width': '90px';
    readonly '--office-select-option-active': 'color-mix(in srgb, var(--office-accent, #2563eb) 20%, var(--office-popover, #ffffff))';
    readonly '--office-select-ribbon-menu-width': '192px';
    readonly '--office-font-picker-max-height': '320px';
    readonly '--office-font-picker-width': '256px';
    readonly '--office-chevron-size': '6px';
    readonly '--office-ribbon-combo-height': '28px';
    readonly '--office-ribbon-icon-select-width': '36px';
    readonly '--office-search-width': '320px';
    readonly '--office-print-preview-width': '420px';
    readonly '--office-find-max-width': '640px';
    readonly '--office-find-bar-height': '40px';
    readonly '--office-find-replace-field-min-width': '120px';
    readonly '--office-find-replace-select-min-width': '150px';
    readonly '--office-ruler-size': '18px';
    readonly '--office-avatar-size': '48px';
    readonly '--office-avatar-color': 'var(--office-muted-foreground, #6b7280)';
    readonly '--office-toast-width': '360px';
    readonly '--office-comments-pane-width': '300px';
    readonly '--office-comment-avatar-size': '24px';
    readonly '--office-account-field-width': '320px';
    readonly '--office-color-swatch-gap': 'var(--office-space-1, 4px)';
    readonly '--office-gallery-trigger-height': '24px';
    readonly '--office-gallery-strip-background': 'color-mix(in srgb, var(--office-surface, #f3f4f6) 30%, transparent)';
    readonly '--office-gallery-command-min-width': '54px';
    readonly '--office-gallery-command-max-width': '78px';
    readonly '--office-gallery-command-height': '58px';
    readonly '--office-gallery-command-icon': '24px';
    readonly '--office-gallery-popup-max-height': '65vh';
    readonly '--office-title-bar-height': '36px';
    readonly '--office-title-bar-below-height': '28px';
    readonly '--office-title-bar-background': 'var(--office-surface, #f3f4f6)';
    readonly '--office-title-bar-foreground': 'var(--office-foreground, #1f2937)';
    readonly '--office-title-bar-border': 'var(--office-border, #d1d5db)';
    readonly '--office-title-bar-mark-size': '20px';
    readonly '--office-title-bar-mark-background': 'var(--office-accent, #2563eb)';
    readonly '--office-title-bar-mark-foreground': 'var(--office-accent-foreground, #ffffff)';
    readonly '--office-title-bar-name-foreground': 'var(--office-title-bar-foreground, var(--office-foreground, #1f2937))';
    readonly '--office-title-bar-result-selected': 'var(--office-selected, #e5e7eb)';
    readonly '--office-title-bar-name-max-width': '240px';
    readonly '--office-title-bar-name-max-width-narrow': '140px';
    readonly '--office-title-bar-search-max-width': '448px';
    readonly '--office-title-bar-results-max-height': '256px';
    readonly '--office-word-brand': '#185abd';
    readonly '--office-excel-brand': '#107c41';
    readonly '--office-powerpoint-brand': '#c43e1c';
    readonly '--office-visio-brand': '#3955a3';
    readonly '--office-app-brand-foreground': '#ffffff';
    readonly '--office-teams-brand': '#5b5fc7';
    readonly '--office-teams-brand-hover': 'light-dark(color-mix(in srgb, var(--office-teams-brand, #5b5fc7) 85%, #000), color-mix(in srgb, var(--office-teams-brand, #5b5fc7) 85%, #fff))';
    readonly '--office-teams-brand-pressed': '#3f4296';
    readonly '--office-teams-brand-subtle': '#e8ebfa';
    readonly '--office-teams-brand-foreground': '#ffffff';
    /** The brand as text on the panel or a brand-subtle fill: at least 4.5:1. */
    readonly '--office-teams-brand-ink': 'light-dark(var(--office-teams-brand, #5b5fc7), color-mix(in srgb, var(--office-teams-brand, #5b5fc7) 60%, #fff))';
    readonly '--office-teams-rail': '#ebebeb';
    readonly '--office-teams-panel': '#f5f5f5';
    readonly '--office-teams-bubble': '#f5f5f5';
    readonly '--office-teams-bubble-own': '#e8ebfa';
    readonly '--office-teams-divider': '#e0e0e0';
    readonly '--office-teams-text-subtle': '#616161';
    readonly '--office-teams-message-gap': 'var(--office-space-3)';
    readonly '--office-teams-message-padding': 'var(--office-space-2) var(--office-space-3)';
    readonly '--office-presence-available': '#6bb700';
    readonly '--office-presence-busy': '#c50f1f';
    readonly '--office-presence-away': '#eaa300';
    readonly '--office-presence-offline': '#8a8886';
    readonly '--office-file-docx': '#2b579a';
    readonly '--office-file-xlsx': '#217346';
    readonly '--office-file-pptx': '#c43e1c';
    readonly '--office-file-vsdx': '#3955a3';
    readonly '--office-file-other': '#6b7280';
    readonly '--office-call-background': '#292929';
    readonly '--office-call-tile': '#3d3d3d';
    readonly '--office-call-foreground': '#ffffff';
    readonly '--office-call-muted-foreground': '#c8c8c8';
    readonly '--office-call-control': '#3d3d3d';
    readonly '--office-call-control-hover': '#525252';
    readonly '--office-call-danger': '#c4314b';
    readonly '--office-call-danger-hover': '#a72a40';
    readonly '--office-call-live': '#6bb700';
    readonly '--office-call-scrim': 'rgb(0 0 0 / 60%)';
    readonly '--office-shadow-teams': '0 2px 4px rgb(0 0 0 / 14%), 0 0 2px rgb(0 0 0 / 12%)';
};
export type OfficeToken = keyof typeof OFFICE_TOKENS;
/** Whether a token's default reads another token, so it resolves where it is read. */
export declare function isDerivedToken(name: OfficeToken): boolean;
/** `var(--office-…, <default>)` for a declared token. The default comes from the table. */
export declare function tok(name: OfficeToken): string;
/** The standard keyboard focus ring. */
export declare const FOCUS_RING: string;
/**
 * Layout breakpoints. CSS forbids custom properties in media queries, so these are the only
 * lengths written literally; every control uses these two.
 */
export declare const COMPACT = "(max-width: 767px)";
export declare const TOUCH = "(pointer: coarse), (max-width: 767px)";
