/**
 * Canonical control tokens: one place that owns the field, focus-ring, density
 * and checkbox treatments every shared primitive (`pptx-ui-search`,
 * `pptx-ui-select`, `pptx-ui-checkbox`, `pptx-ui-radio`, `pptx-ui-switch`) and the normalised native controls read.
 *
 * The values are defaults; a viewer root, the host application or a theme can override any
 * of them without touching a component. Colours alias the existing `--pptx-*`
 * theme variables, so light, dark and custom themes keep working.
 */
export declare const CONTROL_TOKENS: {
    readonly '--pptx-field-border': 'var(--pptx-input, #374151)';
    readonly '--pptx-field-border-focus': 'var(--pptx-ring, #6366f1)';
    readonly '--pptx-field-bg': 'var(--pptx-card, #111827)';
    readonly '--pptx-field-fg': 'var(--pptx-card-foreground, #f3f4f6)';
    readonly '--pptx-field-placeholder': 'var(--pptx-muted-foreground, #9ca3af)';
    readonly '--pptx-field-radius': '5px';
    readonly '--pptx-field-height': '28px';
    readonly '--pptx-field-height-lg': '40px';
    readonly '--pptx-field-padding-x': '7px';
    readonly '--pptx-focus-ring-color': 'var(--pptx-ring, #6366f1)';
    readonly '--pptx-focus-ring-width': '2px';
    readonly '--pptx-focus-ring-offset': '2px';
    readonly '--pptx-space-1': '4px';
    readonly '--pptx-space-2': '8px';
    readonly '--pptx-space-3': '12px';
    readonly '--pptx-space-4': '16px';
    readonly '--pptx-row-height': '28px';
    readonly '--pptx-row-height-nav': '40px';
    readonly '--pptx-touch-target': '44px';
    readonly '--pptx-checkbox-size': '16px';
    readonly '--pptx-checkbox-size-touch': '22px';
    readonly '--pptx-checkbox-radius': '3px';
    readonly '--pptx-checkbox-border': 'var(--pptx-input, #374151)';
    readonly '--pptx-checkbox-bg': 'var(--pptx-background, #030712)';
    readonly '--pptx-checkbox-accent': 'var(--pptx-primary, #6366f1)';
    readonly '--pptx-checkbox-accent-fg': 'var(--pptx-primary-foreground, #fff)';
    readonly '--pptx-radio-dot-size': '8px';
    readonly '--pptx-radio-dot-size-touch': '10px';
    readonly '--pptx-switch-width': '32px';
    readonly '--pptx-switch-height': '16px';
    readonly '--pptx-switch-track': 'var(--pptx-border, #374151)';
    readonly '--pptx-switch-track-on': 'var(--pptx-primary, #6366f1)';
    readonly '--pptx-switch-thumb': 'var(--pptx-primary-foreground, #fff)';
    readonly '--pptx-switch-knob-size': '12px';
    readonly '--pptx-switch-knob-offset': '2px';
    readonly '--pptx-switch-knob-travel': 'calc(var(--pptx-switch-width, 32px) - var(--pptx-switch-knob-size, 12px) - 2 * var(--pptx-switch-knob-offset, 2px))';
};
export type ControlToken = keyof typeof CONTROL_TOKENS;
/**
 * `var()` reference for a token, with its canonical default as the fallback.
 *
 * Defaults are resolved where the token is read rather than declared on
 * `:root`: colour defaults alias the viewer's `--pptx-*` theme variables, which
 * are set on the viewer root and would not be visible from `:root`.
 */
export declare function tok(name: ControlToken): string;
/** The focus ring every shared control draws for keyboard focus. */
export declare const FOCUS_RING: string;
//# sourceMappingURL=control-tokens.d.ts.map