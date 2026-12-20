/**
 * equation-templates: the shared catalogue of pre-built equation templates
 * shown in every binding's equation editor dialog (React's
 * `EquationEditorDialog` is the reference implementation). Each entry pairs a
 * LaTeX source with an i18n key (plus an English fallback label) so the
 * gallery tiles render identically across React, Vue, Angular, Svelte, and
 * Vanilla.
 */
/** Describes a pre-built equation template shown in the template gallery. */
export interface EquationTemplate {
    /** Human-readable label (English fallback). */
    label: string;
    /** LaTeX source for the template equation. */
    latex: string;
    /** i18n translation key for the template name. */
    i18nKey: string;
}
/** Pre-defined equation templates covering common mathematical formulas. */
export declare const EQUATION_TEMPLATES: readonly EquationTemplate[];
//# sourceMappingURL=equation-templates.d.ts.map