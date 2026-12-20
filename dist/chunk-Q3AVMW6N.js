import { chartDesignPick } from './chunk-4TN5ULAX.js';
import { CHART_EX_FAMILIES, setChartType, setChartExLegend, setChartLegend, switchChartRowColumn, setChartTitleVisible, setChartDataLabels } from 'ooxml-core/chart';
import { editDocxChart, editDocxChartEx, applyDocxChartDesign } from 'ooxml-core/docx';
import { selectedChart, replaceSelectedChart } from 'ooxml-core/docx/ui';

var DOCX_CHART_TYPES = [
  ["column", "chart.type.column"],
  ["bar", "chart.type.bar"],
  ["line", "chart.type.line"],
  ["area", "chart.type.area"],
  ["pie", "chart.type.pie"],
  ["doughnut", "chart.type.doughnut"],
  ["scatter", "chart.type.scatter"],
  ["radar", "chart.type.radar"]
], DOCX_CHART_EX_TYPES = CHART_EX_FAMILIES.map(
  (family) => [
    `cx:${family}`,
    `chart.type.${family === "clusteredColumn" ? "histogram" : family}`
  ]
);
function chartExPickerFamily(type) {
  let family = type.startsWith("cx:") ? type.slice(3) : "";
  return CHART_EX_FAMILIES.includes(family) ? family : void 0;
}
var DOCX_CHART_GROUPINGS = [
  ["clustered", "Clustered"],
  ["stacked", "Stacked"],
  ["percentStacked", "100% Stacked"]
], DOCX_GROUPED_CHART_TYPES = ["column", "bar"];
function chartTypeTarget(type, grouping) {
  return type === "column" || type === "bar" ? {
    kind: "bar",
    barDirection: type === "bar" ? "bar" : "col",
    grouping: grouping === "stacked" || grouping === "percentStacked" ? grouping : "clustered"
  } : { kind: DOCX_CHART_TYPES.some(([id]) => id === type) ? type : "bar" };
}
function chartPickerChoice(chart) {
  let group = chart.chartSpace?.plotArea.groups[0], kind = group?.kind ?? "bar", type = kind === "bar" ? group?.barDirection === "bar" ? "bar" : "column" : String(kind), grouping = group?.grouping === "stacked" || group?.grouping === "percentStacked" ? group.grouping : "clustered";
  return { type, grouping };
}
function editSelectedChart(view, edit) {
  let selected = selectedChart(view.state);
  if (!view.editable || !selected?.editable) return false;
  let next = edit(selected.chart);
  if (next === selected.chart) return true;
  let tr = replaceSelectedChart(view.state, next);
  return tr ? (view.dispatch(tr), true) : false;
}
function setSelectedChartType(view, type, grouping) {
  return editSelectedChart(
    view,
    (chart) => editDocxChart(chart, (space) => setChartType(space, chartTypeTarget(type, grouping)))
  );
}
function setSelectedChartLegend(view, value) {
  return editSelectedChart(
    view,
    (chart) => chart.chartExSpace ? editDocxChartEx(
      chart,
      (space) => setChartExLegend(space, { visible: value !== "none", position: value })
    ) : editDocxChart(
      chart,
      (space) => value === "none" ? setChartLegend(space, { visible: false }) : setChartLegend(space, { position: value })
    )
  );
}
function switchSelectedChartRowColumn(view) {
  return editSelectedChart(
    view,
    (chart) => editDocxChart(chart, (space) => switchChartRowColumn(space))
  );
}
function toggleSelectedChartElement(view, element) {
  return editSelectedChart(
    view,
    (chart) => editDocxChart(chart, (space) => {
      if (element === "title") {
        let visible = !space.autoTitleDeleted && !!space.title;
        return setChartTitleVisible(space, !visible);
      }
      if (element === "legend")
        return setChartLegend(space, space.legend ? { visible: false } : { position: "r" });
      if (element === "dataLabels") {
        let hasLabels = space.plotArea.groups.some(
          (g) => g.dataLabels?.showValue || g.series.some((s) => s.dataLabels?.showValue)
        );
        return setChartDataLabels(
          space,
          hasLabels ? { show: false } : { show: true, showValue: true }
        );
      }
      return space;
    })
  );
}
function applySelectedChartDesign(view, gallery, item) {
  let pick = chartDesignPick(gallery, item);
  return pick ? editSelectedChart(view, (chart) => applyDocxChartDesign(chart, pick)) : false;
}
function runChartAction(view, action) {
  action.key === "legend" ? setSelectedChartLegend(view, action.value) : action.key === "addElement" ? toggleSelectedChartElement(view, action.value) : action.key === "switchRowColumn" ? switchSelectedChartRowColumn(view) : action.key === "design" && applySelectedChartDesign(view, action.gallery, action.item);
}

export { DOCX_CHART_EX_TYPES, DOCX_CHART_GROUPINGS, DOCX_CHART_TYPES, DOCX_GROUPED_CHART_TYPES, applySelectedChartDesign, chartExPickerFamily, chartPickerChoice, chartTypeTarget, editSelectedChart, runChartAction, setSelectedChartLegend, setSelectedChartType, switchSelectedChartRowColumn, toggleSelectedChartElement };
