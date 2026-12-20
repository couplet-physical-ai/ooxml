import type { VisioTextOccurrence } from 'ooxml-core/visio/ui';
import type { ViewerState } from './controller.js';
import type { FindBar } from './viewer-search.js';
export declare const sameTextOccurrence: (a: VisioTextOccurrence, b: VisioTextOccurrence) => boolean;
/** Occurrence status is presentation only; the controller and core own all matching. */
export declare function renderReplaceStatus(bar: FindBar, state: ViewerState, matches: readonly VisioTextOccurrence[], current: VisioTextOccurrence | undefined, pending: boolean, summary: string): void;
