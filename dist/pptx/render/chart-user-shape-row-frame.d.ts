/**
 * Ancestor-frame helpers for a chart overlay row addressed by path.
 *
 * A row nested inside a `cdr:grpSp` has its own position/size as `off`/`ext`
 * EMU in its immediate parent's child coordinate space (`a:chOff`/`a:chExt`),
 * meaningless read as bare numbers. This composes the same ratio math core's
 * `flattenChartUserShapes` (`chart-user-shapes-parser.ts`) uses for
 * rendering, but stops at the row's own node instead of only leaves, so ANY
 * row (including a nested `grpSp` group header) can be read/written as a
 * `from`/`to` fraction pair, matching how a top-level `relSizeAnchor` row
 * already edits (`chart-user-shape-tree.ts`'s `ChartUserShapeRow.from`/`to`).
 *
 * The fraction is exactly chart-relative when the row's outermost anchor is
 * a `relSizeAnchor` (its `from`/`to` already span the whole chart, so
 * composing through nested groups yields a further chart-wide fraction).
 * Under an `absSizeAnchor` the fraction is relative to the anchor's own box
 * instead: its `from` is chart-relative but `ext` is a fixed EMU size, so a
 * group child's position within it cannot be re-expressed as a further
 * chart-wide fraction without the chart's live pixel size (the same
 * approximation `flattenChartUserShapes`'s `absGroupOffsetEmu` already makes
 * for rendering).
 *
 * See the sibling `chart-user-shape-group-child.ts` for "insert a new shape
 * into an existing group" (a separate file to stay under the repo's 300-LOC
 * guideline).
 *
 * @module render/chart-user-shape-row-frame
 */
import type { PptxChartUserShape, PptxChartUserShapeGroupTransform } from 'ooxml-core/pptx';
/** A nested row's position/size as a fraction pair, ready for the same `from`/`to` editor a top-level `relSizeAnchor` row uses. */
export interface ChartUserShapeRowChartBox {
    anchor: 'rel' | 'abs';
    from: {
        x: number;
        y: number;
    };
    to: {
        x: number;
        y: number;
    };
}
/**
 * Read a nested row's position/size as a `from`/`to` fraction pair (see this
 * module's doc for what the fraction is relative to). `undefined` for a
 * top-level row (which already carries its own `from`/`to`/`ext` directly,
 * see `ChartUserShapeRow`) or an unresolvable path.
 */
export declare function getChartUserShapeRowChartBox(userShapes: ReadonlyArray<PptxChartUserShape> | undefined, path: readonly number[]): ChartUserShapeRowChartBox | undefined;
/**
 * Write a nested row's `from`/`to` fraction pair back as EMU `off`/`ext` in
 * its immediate parent's child space, inverting {@link getChartUserShapeRowChartBox}'s
 * composition. Every ancestor group above the target is left untouched (its
 * own `off`/`ext`/`chOff`/`chExt` do not change); when the target itself is a
 * `grpSp`, its `transform.off`/`.ext` are kept in sync with the top-level
 * `off`/`ext` the serializer does not otherwise read (see
 * `chart-user-shapes-serializer.ts`'s `buildGroupNode`, which reads
 * `group.transform`, not the child-level convenience `off`/`ext` fields).
 * Rounds to whole EMU so repeated edits do not accumulate float drift.
 */
export declare function withChartUserShapeRowChartBoxUpdated(userShapes: ReadonlyArray<PptxChartUserShape> | undefined, path: readonly number[], box: Pick<ChartUserShapeRowChartBox, 'from' | 'to'>): PptxChartUserShape[];
/** A group's own `chOff`/`chExt` (its own child coordinate space), for sizing a new child that lands inside it. */
export declare function getChartUserShapeGroupTransform(userShapes: ReadonlyArray<PptxChartUserShape> | undefined, groupPath: readonly number[]): PptxChartUserShapeGroupTransform | undefined;
//# sourceMappingURL=chart-user-shape-row-frame.d.ts.map