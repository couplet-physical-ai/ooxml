import { workbookChartTheme } from './chunk-FIUHD3UQ.js';
import { chartExSpaceFormatSource } from './chunk-QSTFDOIF.js';
import { defineChartExOptions } from './chunk-MW5AZHP5.js';
import { activeChartEx } from './chunk-PMQ7DCUC.js';
import './chunk-SYGHA7SR.js';
import { defineChartDataSheet, CHART_DATA_SHEET_ENGLISH } from './chunk-2TCULM42.js';
import { defineChartFormatPane } from './chunk-3XKF7JBA.js';
import './chunk-HN33O5PV.js';
import './chunk-MAEH2HZS.js';
import './chunk-RC3W3CDI.js';
import './chunk-O2P4IQXC.js';
import { applyChartExEditAction, applyChartExSpaceDataSheetEdits, applyChartExEditIntent } from 'ooxml-core/chart';
import { xlsxChartExDataSheet } from 'ooxml-core/xlsx';
import { normalizeLocale } from 'ooxml-core/i18n';

var keys = Object.keys(CHART_DATA_SHEET_ENGLISH), localized = {
  de: [
    "Daten",
    "Kategorie hinzuf\xFCgen",
    "Datenreihe hinzuf\xFCgen",
    "Kat.",
    "Datenreihe",
    "Kategorie entfernen",
    "Datenreihe entfernen",
    "Kategorien",
    "Datenreihe {number}",
    "Kategorien {number}",
    "{name}, Wert {number}",
    "{series} Datenreihen \xB7 {categories} Kategorien",
    "Eine Zahl eingeben"
  ],
  fr: [
    "Donn\xE9es",
    "Ajouter une cat\xE9gorie",
    "Ajouter une s\xE9rie",
    "Cat.",
    "S\xE9rie",
    "Supprimer la cat\xE9gorie",
    "Supprimer la s\xE9rie",
    "Cat\xE9gories",
    "S\xE9rie {number}",
    "Cat\xE9gories {number}",
    "Valeur {number} de {name}",
    "{series} s\xE9ries \xB7 {categories} cat\xE9gories",
    "Saisir un nombre"
  ],
  es: [
    "Datos",
    "Agregar categor\xEDa",
    "Agregar serie",
    "Cat.",
    "Serie",
    "Quitar categor\xEDa",
    "Quitar serie",
    "Categor\xEDas",
    "Serie {number}",
    "Categor\xEDas {number}",
    "Valor {number} de {name}",
    "{series} series \xB7 {categories} categor\xEDas",
    "Introduzca un n\xFAmero"
  ],
  "zh-CN": [
    "\u6570\u636E",
    "\u6DFB\u52A0\u7C7B\u522B",
    "\u6DFB\u52A0\u7CFB\u5217",
    "\u7C7B\u522B",
    "\u7CFB\u5217",
    "\u5220\u9664\u7C7B\u522B",
    "\u5220\u9664\u7CFB\u5217",
    "\u7C7B\u522B",
    "\u7CFB\u5217 {number}",
    "\u7C7B\u522B {number}",
    "{name} \u7684\u6570\u503C {number}",
    "{series} \u4E2A\u7CFB\u5217 \xB7 {categories} \u4E2A\u7C7B\u522B",
    "\u8BF7\u8F93\u5165\u6570\u5B57"
  ]
};
function chartDataSheetLabels(locale) {
  let normalized = normalizeLocale(locale, ["en", "de", "fr", "es", "zh-CN"], "en");
  return normalized === "en" ? CHART_DATA_SHEET_ENGLISH : Object.fromEntries(
    keys.map((key, index) => [key, localized[normalized][index] ?? CHART_DATA_SHEET_ENGLISH[key]])
  );
}

// src/xlsx/chart-ex-pane.ts
function createChartExPane(ctx) {
  let doc = ctx.host.ownerDocument;
  defineChartExOptions(doc.defaultView?.customElements), defineChartDataSheet(doc.defaultView?.customElements), defineChartFormatPane(doc.defaultView?.customElements);
  let element = doc.createElement("aside");
  element.className = "xve-chart-series-pane", element.hidden = true;
  let options = doc.createElement("office-ui-chart-ex-options"), sheet = doc.createElement("office-ui-chart-data-sheet"), format = doc.createElement("office-ui-chart-format-pane"), closeButton = doc.createElement("button");
  closeButton.type = "button";
  let error = doc.createElement("p");
  error.setAttribute("role", "status");
  let close = () => {
    element.hidden = true, ctx.grid()?.focus();
  };
  closeButton.addEventListener("click", close), element.append(closeButton, options, sheet, error, format);
  let refresh = () => {
    if (element.hidden) return;
    let found = activeChartEx(ctx), book = ctx.workbook();
    if (!found || !book) return close();
    options.space = found.drawing.chartExSpace, options.locale = ctx.locale(), options.disabled = ctx.readOnly() || !ctx.commands.isEnabled("chart.format-area"), format.source = chartExSpaceFormatSource(found.drawing.chartExSpace, workbookChartTheme(book)), format.locale = ctx.locale(), format.disabled = options.disabled, closeButton.textContent = ctx.t("Close"), element.setAttribute("aria-label", ctx.t("Chart"));
    try {
      sheet.data = xlsxChartExDataSheet(book, ctx.activeSheet(), found.index), sheet.disabled = options.disabled, sheet.labels = chartDataSheetLabels(ctx.locale()), sheet.locale = ctx.locale(), sheet.hidden = !1;
    } catch {
      sheet.hidden = true;
    }
  }, apply = (operation) => {
    let found = activeChartEx(ctx);
    if (!(!found || ctx.readOnly() || !ctx.commands.isEnabled("chart.format-area"))) {
      try {
        ctx.session()?.editChartEx(ctx.activeSheet(), found.index, operation), error.textContent = "";
      } catch {
        error.textContent = ctx.t("This chart element cannot take that setting.");
      }
      refresh();
    }
  };
  return options.addEventListener(
    "office-chart-ex-edit",
    (event) => apply((space) => applyChartExEditAction(space, event.detail.action))
  ), sheet.addEventListener(
    "office-chart-data-change",
    (event) => apply(
      (space) => applyChartExSpaceDataSheetEdits(space, event.detail.edits)
    )
  ), format.addEventListener("office-chart-format-edit", (event) => {
    let intent = event.detail.intent;
    intent && apply((space) => applyChartExEditIntent(space, intent));
  }), format.addEventListener("office-chart-format-target", (event) => {
    format.target = event.detail.target;
  }), format.addEventListener("office-chart-format-close", close), { element, refresh, open: () => {
    !activeChartEx(ctx) || ctx.readOnly() || (element.hidden = false, error.textContent = "", refresh());
  }, relocalize: refresh };
}

export { createChartExPane };
