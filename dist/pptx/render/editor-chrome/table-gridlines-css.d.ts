/**
 * Table Layout > View Gridlines: dashed lines on the cell edges of the tables in the editing canvas
 * (`[data-pptx-viewport]`), switched on by the attribute the viewer puts on its root (or the
 * container inside it). It is an outline, so it never changes a cell's border or layout. An export
 * and a print render their own tree without this stylesheet; some viewers present inside the
 * editing viewport, so the slide show is excluded by its `data-pptx-presenting` mark.
 */
export declare const EDITOR_TABLE_GRIDLINES_CSS = "\n  [data-pptx-table-gridlines=\"on\"] [data-pptx-viewport] [data-pptx-element=\"true\"] table td:not([data-pptx-presenting] *) {\n    outline: 1px dashed color-mix(in srgb, currentColor 45%, transparent);\n    outline-offset: -1px;\n  }\n  /* The View Gridlines button while it is on. */\n  [data-office-gallery] .trigger.command[aria-pressed=\"true\"] {\n    border-color: var(--office-border); background: var(--office-selected);\n  }\n  @media (forced-colors: active) {\n    [data-office-gallery] .trigger.command[aria-pressed=\"true\"] {\n      outline: var(--office-focus-width) solid Highlight; border-color: Highlight;\n    }\n  }\n";
//# sourceMappingURL=table-gridlines-css.d.ts.map