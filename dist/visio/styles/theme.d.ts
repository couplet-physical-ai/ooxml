/**
 * The viewer's colours follow the shared `--office-*` theme (light/dark, the launcher's choice).
 * The `--vv-*` custom properties stay as optional host overrides and appear only in this block.
 * `inch` is not a colour: it is the canvas scale set by `viewer-canvas.ts`.
 */
export declare const visioThemeAliases = ":host {\n  color-scheme:var(--office-color-scheme,light);\n  --_vv-font:var(--vv-font,var(--office-font,'Segoe UI',Arial,sans-serif));\n  --_vv-bg:var(--vv-background,var(--office-surface,#eceae8));\n  --_vv-surface:var(--vv-surface,var(--office-background,#fff));\n  --_vv-secondary:var(--vv-secondary,var(--office-surface,#f3f2f1));\n  --_vv-ink:var(--vv-ink,var(--office-foreground,#1f1f1f));\n  --_vv-muted:var(--vv-muted,var(--office-muted-foreground,#605e5c));\n  --_vv-border:var(--vv-border,var(--office-border,#e1dfdd));\n  --_vv-accent:var(--vv-accent,var(--office-accent,#3955a3));\n  --_vv-accent-soft:var(--vv-accent-soft,color-mix(in srgb,var(--_vv-accent) 10%,transparent));\n  --_vv-accent-ink:var(--vv-accent-ink,var(--office-accent-foreground,#fff));\n  --_vv-accent-text:var(--vv-accent-text,var(--vv-accent,var(--office-accent-ink,light-dark(var(--_vv-accent),color-mix(in srgb,var(--_vv-accent) 60%,#fff)))));\n  --_vv-focus:var(--vv-focus,var(--office-ring,var(--_vv-accent)));\n  --_vv-danger:var(--vv-danger,var(--office-danger,#b42318));\n  --_vv-shadow:var(--vv-shadow,var(--office-shadow,0 2px 8px rgb(0 0 0 / 14%)));\n  --_vv-status-bg:var(--vv-status-background,var(--_vv-surface));\n  --_vv-status-ink:var(--vv-status-ink,var(--_vv-ink));\n}\n:host([status-bar='colorful']) {\n  --_vv-status-bg:var(--vv-status-background,var(--_vv-accent));\n  --_vv-status-ink:var(--vv-status-ink,var(--_vv-accent-ink));\n}\n";
/**
 * Feeds the shared controls (ribbon, dialogs) from the aliases above. It sits on the shadow
 * root's children, not on `:host`, because a custom property cannot read the value it replaces.
 */
export declare const visioThemeBridge: string;
