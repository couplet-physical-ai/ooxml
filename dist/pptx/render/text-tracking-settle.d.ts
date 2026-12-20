import { type RunFontSpec } from './text-metric-tracking.js';
/** Marks a run whose tracking was measured against a stand-in face; holds the authored px. */
export declare const TRACKING_PENDING_VAR = "--pptx-tracking-pending";
/**
 * The marker for a run with this font, or `undefined` when the deck font is painted (or not
 * measured), so its spacing cannot depend on which stand-in is loaded. Arms the settle.
 */
export declare function trackingPendingStyle(font: RunFontSpec, authoredPx: number): Record<string, string> | undefined;
/** Give every marked run under `root` the spacing for the face it now paints. */
export declare function settleTracking(root?: ParentNode): number;
/** Start watching for loaded fonts (once per page). Costs nothing before a run is marked. */
export declare function armTrackingSettle(): void;
//# sourceMappingURL=text-tracking-settle.d.ts.map