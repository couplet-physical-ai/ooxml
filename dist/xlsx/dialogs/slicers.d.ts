import { type EditorContext } from 'ooxml-core/xlsx/ui';
/** Insert Slicers: one check box per table column or PivotTable field. */
export declare function openInsertSlicer(ctx: EditorContext): Promise<boolean | undefined>;
/** Slicer Settings: caption, header, sort order and items without data. */
export declare function openSlicerSettings(ctx: EditorContext): Promise<boolean | undefined>;
/**
 * Report Connections: one check box per PivotTable built on the slicer's pivot cache; the slicer
 * filters the checked ones.
 */
export declare function openReportConnections(ctx: EditorContext): Promise<boolean | undefined>;
/** Insert Timelines: one check box per date field of the PivotTable. */
export declare function openInsertTimeline(ctx: EditorContext): Promise<boolean | undefined>;
/** Timeline Settings: caption, visible parts and time level. */
export declare function openTimelineSettings(ctx: EditorContext): Promise<boolean | undefined>;
