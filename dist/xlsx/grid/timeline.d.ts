import { type SlicerFrameObject, type Workbook } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
/** The timeline, its cache and the view behind a frame, or undefined when unresolved. */
export declare function timelineOf(workbook: Workbook | undefined, frame: SlicerFrameObject, locale?: string): {
    timeline: import("ooxml-core/xlsx").Timeline;
    cache: import("ooxml-core/xlsx").TimelineCache;
    view: import("ooxml-core/xlsx").TimelineView;
} | undefined;
/** Paints one timeline (header, level list, period buttons and the selected range). */
export declare function paintTimeline(node: HTMLElement, frame: SlicerFrameObject, width: number, height: number, ctx: EditorContext, workbook: Workbook | undefined): void;
/** The period index under a pointer, from the track's position and cell width. */
export declare function periodAt(track: HTMLElement, clientX: number): number;
