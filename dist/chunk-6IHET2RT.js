import { ribbonIcon } from './chunk-AIVGOBMC.js';
import { translate, localeOf } from './chunk-Z7YCQDRB.js';
import { createRibbonOverflow } from './chunk-H3QEETLK.js';

// src/docx/ribbon-overflow.ts
var GROUP_ICONS = {
  Clipboard: "paste",
  Font: "changeCase",
  Paragraph: "alignLeft",
  Styles: "moreStyles",
  Editing: "find",
  Tables: "table",
  Illustrations: "picture",
  Links: "link",
  "Add-ins": "addIns",
  Pages: "pageBreak",
  Breaks: "sectionNext",
  Media: "picture",
  "Header & Footer": "header",
  Text: "dateTime",
  Symbols: "symbol",
  "Page setup": "margins",
  "Page numbers": "pageNumber",
  Indent: "indent",
  Arrange: "bringForward",
  Proofing: "spelling",
  Tracking: "track",
  Changes: "accept",
  Comments: "comment",
  Language: "spelling",
  "Table of contents": "toc",
  Captions: "caption",
  Footnotes: "footnote",
  Show: "view",
  Zoom: "zoom",
  Views: "view",
  Page: "pageSize",
  Table: "table",
  "Rows & Columns": "rowAbove",
  Merge: "mergeCells",
  "Cell Size": "rowAbove",
  "Cell Alignment": "alignCenter",
  "Table Data": "table",
  Draw: "drawTable"
}, overflow = createRibbonOverflow({
  icon: (_doc, name, size) => ribbonIcon(name, size),
  // Read per sync from the panel's own locale, so a language change reaches the chevron.
  moreLabel: (panel) => translate(localeOf(panel), "More"),
  groupIcons: GROUP_ICONS,
  fallbackIcon: "moreStyles",
  ribbon: ".dve-ribbon",
  command: "button[data-action]",
  naturalWidth: true,
  preferExpanded: (group, panel) => group.dataset.label === "Add-ins" && panel.dataset.panel === "Insert" || panel.clientWidth >= 1600 && group.dataset.label === "Arrange",
  // Table Layout folds as Word's does: Data and Alignment first, then Draw (Draw Table and
  // Eraser), then Cell Size, Merge and the row and column commands, and the Select group last.
  groupPriority: (group) => group.parentElement?.dataset.ribbonTab !== "table-layout" ? 0 : group.dataset.label === "Cell Size" ? 1 : group.dataset.label === "Rows & Columns" || group.dataset.label === "Merge" ? 2 : group.dataset.label === "Table" ? 3 : 0
}); overflow.fitPanel; var attachRibbonOverflow = overflow.attach, closeRibbonOverflow = overflow.close, refitRibbon = overflow.refit;

export { GROUP_ICONS, attachRibbonOverflow, closeRibbonOverflow, refitRibbon };
