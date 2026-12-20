/**
 * Visio's contextual Org Chart tab, as far as positions go: Insert (Subordinate, Coworker,
 * Assistant), Position (Delete Position), Import and Arrange (Layout). It shows while an org chart
 * position is selected (`viewer-contextual-tabs.ts`); `viewer-org-chart.ts` keeps its state.
 * Import builds a chart from a CSV or Excel sheet (Name, Title and Reports To columns); a
 * directory is not read. The Data tab offers the same command, because it needs no selection.
 */
export declare function buildOrgChartPanel(doc: Document, panel: HTMLElement): void;
