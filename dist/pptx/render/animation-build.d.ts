/**
 * `animation-build`: staged-build (`p:bldChart` / `p:bldDgm`) resolution for
 * the native-animation timeline. Maps the parsed OOXML build tokens carried on
 * a {@link PptxNativeAnimation} to the normalized {@link StepBuildDescriptor}
 * mode, plus the pure time->progress and progress->count helpers a staged
 * chart / SmartArt renderer needs. Framework-free, no DOM.
 *
 * @module render/animation-build
 */
import type { PptxNativeAnimation } from 'ooxml-core/pptx';
import type { ChartBuildMode, DiagramBuildMode, ElementAnimationState, StepBuildDescriptor, TimelineStep } from './animation-timeline-types.js';
/** Options controlling how staged-build progress is resolved onto a state. */
export interface ElementBuildStateOptions {
    /**
     * Milliseconds elapsed since the revealing step's click-group started. When
     * provided, a staged-build element's `build.progress` is computed from the
     * step's delay/duration at this time; when omitted, `progress` is `1` (the
     * build is treated as fully revealed, matching discrete click semantics).
     */
    elapsedMs?: number;
}
/**
 * Map a chart build token (`a:bldChart/@bld` or `p:bldOleChart/@bld`) to the
 * normalized {@link ChartBuildMode}. Unknown tokens fall back to `asOne` so an
 * unrecognised build never staggers unexpectedly.
 */
export declare function resolveChartBuildMode(token: string | undefined): ChartBuildMode;
/**
 * Map a diagram build token to the normalized {@link DiagramBuildMode}. Handles
 * both the `a:bldDgm/@bld` set (`allAtOnce`/`one`/`lvlOne`/`lvlAtOnce`) and the
 * broader `p:bldDgm/@bld` set (`whole`, `depthBy*`, `breadthBy*`, directional
 * traversals). `whole`/`allAtOnce` reveal at once; everything staged that is
 * not an explicit level build reveals node-by-node (`byOne`).
 */
export declare function resolveDiagramBuildMode(token: string | undefined): DiagramBuildMode;
/**
 * Derive the static staged-build descriptor for a native animation from its
 * parsed `graphicBuildProperties` (chart / diagram sub-builds) and
 * `smartArtBuild` (`p:bldDgm/@bld`) fields.
 *
 * Returns `undefined` when the animation carries no staged build, or when the
 * build resolves to a whole-element reveal (`asOne`) that a staged renderer
 * would treat identically to the existing whole-element entrance, so callers
 * only attach a descriptor when it actually changes reveal behaviour.
 */
export declare function resolveStepBuildDescriptor(anim: PptxNativeAnimation): StepBuildDescriptor | undefined;
/**
 * Compute the 0..1 build progress at a playback time.
 *
 * @param timing - The revealing step's `delayMs` (relative to its click-group
 *   start) and `durationMs`.
 * @param elapsedMs - Milliseconds elapsed since the click-group started.
 * @returns 0 before the step's delay elapses, ramping linearly to 1 at
 *   `delayMs + durationMs`. A non-positive duration snaps straight to 1.
 */
export declare function computeBuildProgress(timing: {
    delayMs: number;
    durationMs: number;
}, elapsedMs: number): number;
/**
 * Map a 0..1 build progress to a whole number of revealed stages given the
 * renderer's own stage COUNT (series / categories / levels / nodes).
 *
 * The reveal is inclusive at the leading edge: progress `0` reveals nothing,
 * any progress above `0` reveals at least one stage, and progress `1` reveals
 * every stage. A consumer treats the returned integer as "reveal the first N
 * stages" for its build mode.
 */
export declare function revealedStageCount(progress: number, totalStages: number): number;
/**
 * Fold a revealing step's staged-build + colour-target + text-style
 * descriptors onto an {@link ElementAnimationState}. Mutates `state` in
 * place, adding `build` (with progress resolved at `options.elapsedMs`),
 * `animatesFill`, `animatesStroke`, and `textStyle` only when the step
 * actually carries those descriptors, so a plain whole-element entrance
 * leaves the state untouched.
 */
export declare function applyStepBuildMetadata(state: ElementAnimationState, step: TimelineStep | undefined, options?: ElementBuildStateOptions): void;
//# sourceMappingURL=animation-build.d.ts.map