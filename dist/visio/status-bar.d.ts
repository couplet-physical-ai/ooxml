/**
 * Visio's status bar on the shared `office-ui-status-bar`: Page n of m, the selection's Width,
 * Height and Angle, and the drawing language on the left; Presentation Mode and the shared zoom
 * slider on the right. Announcements go to a visually hidden live region; only errors show.
 */
export declare function createStatusBar(doc: Document): HTMLElement;
/** The status bar's language: the viewer's `lang`, else the browser's, as Visio names it. */
export declare function statusLanguage(tag: string): string;
/**
 * Visio's page bar under the drawing: the shared document tab strip with the All pages list and
 * Insert Page after the tabs, enabled for an editable source-backed drawing.
 */
export declare function createPageTabs(doc: Document): HTMLElement;
