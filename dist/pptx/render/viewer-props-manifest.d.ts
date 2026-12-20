/**
 * The shared PowerPoint viewer surface, as one manifest.
 *
 * All five bindings (react, vue, angular, svelte, vanilla) ship the same viewer, and their
 * public props, inputs, options and events used to drift one binding at a time. This file names
 * every concept once. `viewers/pptx/scripts/check-viewer-props.mjs` reads each binding's public
 * type from source and fails when a binding exposes something the manifest does not list, or
 * lacks something the manifest expects, unless the manifest records the exception and why.
 *
 * Naming follows each framework: a concept has a canonical camelCase id, and a binding spells
 * it by rule (events) or by an explicit override in `names` (props). Idiomatic differences
 * stay (`content` against `source`, `canEdit` against `editable`, `className` against `class`);
 * a concept a binding does not have goes in `absent` with the reason, so a missing prop is
 * always a decision on record rather than an accident.
 *
 * Framework-neutral and dependency-free on purpose: the check loads it as plain TypeScript.
 */
export declare const VIEWER_BINDINGS: readonly ['react', 'vue', 'angular', 'svelte', 'vanilla'];
export type ViewerBinding = (typeof VIEWER_BINDINGS)[number];
export interface ViewerSurfaceEntry {
    /** Canonical camelCase name of the concept. */
    readonly id: string;
    /** How a binding spells it when that is not the default for its kind. */
    readonly names?: Readonly<Partial<Record<ViewerBinding, string>>>;
    /** Bindings that intentionally lack it, with the reason. */
    readonly absent?: Readonly<Partial<Record<ViewerBinding, string>>>;
}
/** Props, inputs and options. Callbacks are events (see {@link VIEWER_EVENTS}). */
export declare const VIEWER_PROPS: readonly ViewerSurfaceEntry[];
/**
 * Events. Default spelling by binding: react `onX`, vue `x-y` emit, angular `xY` output,
 * svelte `onxy`, vanilla `onX`. Vue and Angular take some host callbacks as props or inputs
 * (`onHyperlinkClick`, `onOpenFile`, `onThemeChange`, `onLocaleChange`); those are named in
 * `names`.
 */
export declare const VIEWER_EVENTS: readonly ViewerSurfaceEntry[];
/** The name a binding gives a prop: its override, else the canonical id. */
export declare function viewerPropName(entry: ViewerSurfaceEntry, binding: ViewerBinding): string;
/** The name a binding gives an event: its override, else the framework's rule. */
export declare function viewerEventName(entry: ViewerSurfaceEntry, binding: ViewerBinding): string;
export interface ViewerSurfaceDrift {
    binding: ViewerBinding;
    kind: 'prop' | 'event';
    /** What is wrong, in a sentence naming the binding and the member. */
    message: string;
}
/** What one binding publicly exposes, as read from its source (raw names, as spelled). */
export interface ExtractedSurface {
    props: readonly string[];
    events: readonly string[];
}
/** Every difference between the manifest and what the bindings expose; empty when in step. */
export declare function diffViewerSurface(extracted: Readonly<Record<ViewerBinding, ExtractedSurface>>): ViewerSurfaceDrift[];
//# sourceMappingURL=viewer-props-manifest.d.ts.map