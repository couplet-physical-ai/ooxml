/**
 * `chart-reveal-descriptor`: authored-index staged chart reveal.
 *
 * `chart-build.ts`'s `applyChartBuildReveal` infers how many series/categories
 * are revealed purely from elapsed-time PROGRESS (a click-count proxy): stage
 * N is shown once progress crosses N/total. That matches PowerPoint whenever
 * the per-series/per-category `p:par` effects PowerPoint writes fire in
 * natural forward index order, but ECMA-376 does not require that:
 * `p:spTgt/p:graphicEl` (CT_TLGraphicalObjectBuildElement, S19.5.34) names the
 * EXACT `@seriesIdx`/`@categoryIdx`/`@bldStep` each effect reveals, and
 * PowerPoint's own Effect Options exposes "Reverse Order", which authors
 * those effects out of index order.
 *
 * This module derives a reveal descriptor directly from which authored
 * `graphicEl`-carrying steps have actually FIRED so far (in any order),
 * rather than from a time-progress fraction. `chart-build.ts`'s
 * `resolveRevealedChartData` consumes it in place of the count-based path
 * whenever every fired step for a chart carries index data; a deck that mixes
 * indexed and un-indexed steps (or predates this parsing, or uses `bldAsOne`)
 * falls back to the legacy progress-based reveal, since
 * {@link resolveChartRevealDescriptor} returns `undefined` for that case.
 *
 * @module render/chart-reveal-descriptor
 */
import type { PptxNativeAnimation } from 'ooxml-core/pptx';
import type { AnimationTimeline, ChartBuildMode, ChartRevealDescriptor, TimelineStep, TimelineStepGraphicElement } from './animation-timeline-types.js';
/**
 * Extract a step's `p:spTgt/p:graphicEl` index data from its source
 * animation's target, when the target is a shape carrying one. Used by
 * `animation-timeline-builder` when constructing each {@link TimelineStep}.
 */
export declare function extractStepGraphicElement(anim: PptxNativeAnimation): TimelineStepGraphicElement | undefined;
/**
 * Resolve a {@link ChartRevealDescriptor} from the chart-build steps that have
 * fired so far for one element, in any order.
 *
 * @param firedSteps - Every step belonging to the chart's `p:graphicEl` build
 *   that has ACTUALLY fired (survived `@restart` gating) up to the current
 *   playback position. Order does not affect the result: a reversed-order
 *   build reveals the same set regardless of when each stage fired.
 * @param animateBackground - The chart's static `a:bldChart/@animBg` (default
 *   `true`), independent of playback progress.
 * @returns `undefined` when any fired step lacks `graphicElement` index data
 *   (an older/hand-authored deck, or a build with no per-effect indices),
 *   signalling the caller to fall back to the count-based
 *   `applyChartBuildReveal`.
 */
export declare function resolveChartRevealDescriptor(firedSteps: readonly TimelineStep[], animateBackground: boolean): ChartRevealDescriptor | undefined;
/**
 * Collect each chart element's static build MODE + `animateBackground` flag
 * by scanning every step across the whole timeline (main sequence,
 * interactive sequences, and hover sequences), keyed by element id.
 *
 * Mode/animateBackground are authored constants, not playback state, so
 * `TimelineEngine` calls this once at construction rather than per tick.
 */
export declare function collectChartBuildInfo(timeline: AnimationTimeline): ReadonlyMap<string, {
    mode: ChartBuildMode;
    animateBackground: boolean;
}>;
//# sourceMappingURL=chart-reveal-descriptor.d.ts.map