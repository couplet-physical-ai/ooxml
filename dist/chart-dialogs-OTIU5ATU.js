import { defineChartExOptions } from './chunk-MW5AZHP5.js';
import { editSelectedChart, setSelectedChartType, chartExPickerFamily, chartTypeTarget, DOCX_CHART_TYPES, DOCX_CHART_EX_TYPES, DOCX_CHART_GROUPINGS, DOCX_GROUPED_CHART_TYPES, chartPickerChoice } from './chunk-Q3AVMW6N.js';
import './chunk-4TN5ULAX.js';
import './chunk-7WDGZQAW.js';
import { focusView } from './chunk-PZBPXGA7.js';
import { createDialogShell, onDialogDismiss, dialogActions, localizeDialog, setDialogOpen, isDialogOpen } from './chunk-3KBFP3ZH.js';
import { dialogButton } from './chunk-YWXTCBDD.js';
import { translate, localizeElement } from './chunk-Z7YCQDRB.js';
import './chunk-H5AT22L4.js';
import './chunk-XDXV6CB6.js';
import './chunk-IQYJ42MR.js';
import './chunk-H3QEETLK.js';
import './chunk-TZ2VVY2T.js';
import './chunk-SYGHA7SR.js';
import { defineChartDataSheet } from './chunk-2TCULM42.js';
import { defineChartPicker } from './chunk-CKDVQ2AH.js';
import './chunk-U4YVPWTS.js';
import './chunk-TETCYCAV.js';
import './chunk-3XKF7JBA.js';
import './chunk-MZGVOHL4.js';
import './chunk-QHBIZZ3I.js';
import './chunk-7X42NJZ3.js';
import './chunk-4INH5I6K.js';
import './chunk-XGNGEFUC.js';
import './chunk-DHWAV7LQ.js';
import './chunk-MWREP5AP.js';
import './chunk-HN33O5PV.js';
import './chunk-TTNA77S6.js';
import './chunk-WC5W64BE.js';
import './chunk-CTSB7KYE.js';
import './chunk-MAEH2HZS.js';
import './chunk-UBTDBINW.js';
import './chunk-CNLG6MPB.js';
import './chunk-LC3J4FK3.js';
import './chunk-5M7LW5LN.js';
import './chunk-BLDJNF5J.js';
import './chunk-442Y4HNT.js';
import './chunk-RC3W3CDI.js';
import './chunk-O2P4IQXC.js';
import { applyChartExEditAction, setChartType, setChartLegend } from 'ooxml-core/chart';
import { editDocxChartEx, newDocxChartEx, newDocxChart, newChartImage, docxChartPaint, applyDocxChartDataSheetEdits, docxChartDataSheet, editDocxChart } from 'ooxml-core/docx';
import { selectedChart, insertChartImage } from 'ooxml-core/docx/ui';

// src/docx/chart-sheet-labels.ts
function sheetLabels(locale) {
  let t = (key) => translate(locale, `chart.sheet.${key}`);
  return {
    heading: t("heading"),
    addCategory: t("addCategory"),
    addSeries: t("addSeries"),
    addCategoryShort: t("addCategoryShort"),
    addSeriesShort: t("addSeriesShort"),
    removeCategory: t("removeCategory"),
    removeSeries: t("removeSeries"),
    categories: t("categories"),
    seriesName: t("seriesName"),
    categoryLabel: t("categoryLabel"),
    valueCell: t("valueCell"),
    summary: t("summary"),
    invalidNumber: t("invalidNumber")
  };
}

// src/docx/chart-dialogs.ts
function previewChart(value, tile, chart) {
  let title = value.title.trim(), family = chartExPickerFamily(value.type);
  if (family) {
    let preview = newDocxChartEx(family, title && !tile ? { title } : {});
    return tile ? editDocxChartEx(preview, (space) => {
      let { title: _title, legend: _legend, ...rest } = space;
      return rest;
    }) : preview;
  }
  let target = chartTypeTarget(value.type, value.grouping), next = chart ?? newDocxChart(target, title && !tile ? { title } : {});
  if (chart)
    try {
      next = editDocxChart(chart, (space) => setChartType(space, target));
    } catch {
    }
  return tile ? editDocxChart(next, (space) => {
    let { title: _title, ...rest } = space;
    return setChartLegend({ ...rest, autoTitleDeleted: true }, { visible: false });
  }) : next;
}
function pickerLabels(locale) {
  return {
    chartType: translate(locale, "Chart type"),
    grouping: translate(locale, "Grouping"),
    title: translate(locale, "Chart title"),
    data: translate(locale, "Chart data"),
    dataHint: translate(locale, "chart.dataHint"),
    preview: translate(locale, "Preview")
  };
}
function createChartTypeDialog(host, change) {
  let element = createDialogShell(change ? "Change Chart Type" : "Insert Chart", "dve-format-dialog dve-chart-dialog");
  defineChartExOptions();
  let extended = document.createElement("office-ui-chart-ex-options"), extendedClose = dialogButton("OK", true);
  defineChartPicker();
  let picker = document.createElement("office-ui-chart-picker");
  picker.changeOnly = change;
  let message = document.createElement("p");
  message.setAttribute("role", "status");
  let note = document.createElement("p");
  note.setAttribute("role", "note"), note.className = "dve-chart-note";
  let updateNote = () => {
    note.textContent = chartExPickerFamily(picker.value.type) === "regionMap" ? translate(locale, "chart.mapNotice") : "";
  };
  picker.addEventListener("office-chart-change", updateNote);
  let cancel = dialogButton("Cancel"), ok = dialogButton("OK", true), locale = "en", current, hide = () => {
    setDialogOpen(element, false), element.replaceChildren(), current = void 0, focusView(host.view());
  };
  return extendedClose.addEventListener("click", hide), extended.addEventListener("office-chart-ex-edit", (event) => {
    let view = host.view();
    if (view) {
      try {
        editSelectedChart(
          view,
          (chart) => editDocxChartEx(
            chart,
            (space) => applyChartExEditAction(space, event.detail.action)
          )
        ), message.textContent = "";
      } catch {
        message.textContent = translate(locale, "chart.readOnly");
      }
      extended.space = selectedChart(view.state)?.chart.chartExSpace;
    }
  }), cancel.addEventListener("click", hide), onDialogDismiss(element, hide), ok.addEventListener("click", () => {
    let view = host.view(), { type, grouping, title: text } = picker.value;
    if (view?.editable)
      if (change) setSelectedChartType(view, type, grouping);
      else {
        let family = chartExPickerFamily(type), options = text.trim() ? { title: text.trim() } : {}, chart = family ? newDocxChartEx(family, options) : newDocxChart(chartTypeTarget(type, grouping), options), tr = insertChartImage(view.state, newChartImage(chart));
        tr && view.dispatch(tr);
      }
    hide();
  }), picker.drawPreview = (value, size, tile) => {
    try {
      let chart = previewChart(value, tile, current);
      return docxChartPaint(chart, size.width, size.height, host.theme()).svg ?? "";
    } catch {
      return "";
    }
  }, {
    element,
    close: hide,
    setLocale(next) {
      locale = next;
    },
    get isOpen() {
      return isDialogOpen(element);
    },
    open() {
      let view = host.view();
      if (!view?.editable) return;
      let selected = change ? selectedChart(view.state) : void 0;
      if (change && selected?.editable && selected.chart.chartExSpace) {
        extended.space = selected.chart.chartExSpace, extended.locale = locale, message.textContent = "", element.replaceChildren(extended, message, dialogActions(extendedClose)), localizeDialog(element, locale), setDialogOpen(element, true), extendedClose.focus();
        return;
      }
      change && !selected?.editable ? (message.textContent = translate(locale, "chart.readOnly"), element.replaceChildren(message, dialogActions(cancel))) : (current = selected?.chart, picker.types = [...DOCX_CHART_TYPES, ...change ? [] : DOCX_CHART_EX_TYPES].map(
        ([id, label]) => ({ id, label: translate(locale, label) })
      ), picker.groupings = DOCX_CHART_GROUPINGS.map(([id, label]) => ({
        id,
        label: translate(locale, label)
      })), picker.groupedTypes = [...DOCX_GROUPED_CHART_TYPES], picker.labels = pickerLabels(locale), picker.value = current ? { ...chartPickerChoice(current), title: current.title ?? "" } : { type: "column", grouping: "clustered", title: translate(locale, "Chart title") }, updateNote(), element.replaceChildren(picker, note, dialogActions(cancel, ok))), localizeDialog(element, locale), setDialogOpen(element, true), (change && !current ? cancel : ok).focus();
    }
  };
}
function createChartDataDialog(host) {
  let element = createDialogShell("Edit Data", "dve-format-dialog dve-chart-data-dialog");
  defineChartDataSheet(), defineChartExOptions();
  let extended = document.createElement("office-ui-chart-ex-options"), sheet = document.createElement("office-ui-chart-data-sheet"), message = document.createElement("p");
  message.setAttribute("role", "status");
  let close = dialogButton("OK", true), locale = "en", hide = () => {
    setDialogOpen(element, false), element.replaceChildren(), focusView(host.view());
  };
  return close.addEventListener("click", hide), onDialogDismiss(element, hide), sheet.addEventListener("office-chart-data-change", (event) => {
    let view = host.view(), { edits } = event.detail;
    if (!view) return;
    try {
      editSelectedChart(view, (chart2) => applyDocxChartDataSheetEdits(chart2, edits)), message.textContent = "";
    } catch {
      message.textContent = translate(locale, "chart.readOnly");
    }
    extended.space = selectedChart(view.state)?.chart.chartExSpace;
    let chart = selectedChart(view.state)?.chart, data = docxChartDataSheet(chart);
    data && (sheet.data = data);
  }), extended.addEventListener("office-chart-ex-edit", (event) => {
    let view = host.view();
    if (!view) return;
    try {
      editSelectedChart(
        view,
        (chart) => editDocxChartEx(
          chart,
          (space) => applyChartExEditAction(space, event.detail.action)
        )
      ), message.textContent = "";
    } catch {
      message.textContent = translate(locale, "chart.readOnly");
    }
    extended.space = selectedChart(view.state)?.chart.chartExSpace;
    let data = docxChartDataSheet(selectedChart(view.state)?.chart);
    data && (sheet.data = data);
  }), {
    element,
    close: hide,
    setLocale(next) {
      locale = next;
    },
    get isOpen() {
      return isDialogOpen(element);
    },
    open() {
      let view = host.view();
      if (!view?.editable) return;
      let data = docxChartDataSheet(selectedChart(view.state)?.chart);
      if (!data)
        message.textContent = translate(locale, "chart.readOnly"), element.replaceChildren(message, dialogActions(close));
      else {
        sheet.labels = sheetLabels(locale), sheet.locale = locale, sheet.data = data;
        let selected = selectedChart(view.state)?.chart;
        extended.space = selected?.chartExSpace, extended.locale = locale, sheet.disabled = !!selected?.chartExSpace?.chartData.externalData && !selected.workbookPartName, message.textContent = sheet.disabled ? translate(locale, "chart.readOnly") : "", element.replaceChildren(
          ...selected?.chartExSpace ? [extended] : [],
          sheet,
          message,
          dialogActions(close)
        );
      }
      localizeDialog(element, locale), localizeElement(message, locale), setDialogOpen(element, true), close.focus();
    }
  };
}

export { createChartDataDialog, createChartTypeDialog };
