import { chartExSpaceFormatSource } from './chunk-QSTFDOIF.js';
import { editSelectedChart } from './chunk-Q3AVMW6N.js';
import './chunk-4TN5ULAX.js';
import './chunk-7WDGZQAW.js';
import { focusView } from './chunk-PZBPXGA7.js';
import './chunk-Z7YCQDRB.js';
import './chunk-H5AT22L4.js';
import './chunk-XDXV6CB6.js';
import './chunk-IQYJ42MR.js';
import { defineChartFormatPane } from './chunk-3XKF7JBA.js';
import './chunk-HN33O5PV.js';
import './chunk-TTNA77S6.js';
import './chunk-MAEH2HZS.js';
import './chunk-RC3W3CDI.js';
import './chunk-O2P4IQXC.js';
import { applyChartExEditIntent, applyChartEditIntent } from 'ooxml-core/chart';
import { editDocxChartEx, editDocxChart, diagramColorTheme } from 'ooxml-core/docx';
import { selectedChart } from 'ooxml-core/docx/ui';

function createChartFormatPane(host) {
  defineChartFormatPane();
  let element = document.createElement("office-ui-chart-format-pane");
  element.className = "dve-chart-format-pane", element.pictures = true, element.hidden = true;
  let locale, theme, shown, close = () => {
    element.hidden || (element.hidden = true, shown = void 0, focusView(host.view()));
  }, refresh = () => {
    if (element.hidden) return;
    let view = host.view(), selected = view && selectedChart(view.state), chartSpace = selected?.chart.chartSpace;
    if (!view || !selected || !chartSpace && !selected.chart.chartExSpace) {
      close();
      return;
    }
    let nextLocale = host.locale();
    nextLocale !== locale && (locale = nextLocale, element.locale = nextLocale);
    let nextTheme = host.theme();
    nextTheme !== theme && (theme = nextTheme, element.theme = diagramColorTheme(nextTheme)), selected.node !== shown && (shown = selected.node, selected.chart.chartExSpace ? element.source = chartExSpaceFormatSource(
      selected.chart.chartExSpace,
      diagramColorTheme(nextTheme)
    ) : element.chartSpace = chartSpace), element.disabled = !selected.editable || !view.editable || !host.canEdit();
  };
  return element.addEventListener("office-chart-format-edit", (event) => {
    let { intent } = event.detail, view = host.view();
    if (intent && view && host.canEdit())
      try {
        editSelectedChart(
          view,
          (chart) => chart.chartExSpace ? editDocxChartEx(chart, (current) => applyChartExEditIntent(current, intent)) : editDocxChart(chart, (current) => applyChartEditIntent(current, intent))
        );
      } catch {
      }
    shown = void 0, refresh();
  }), element.addEventListener("office-chart-format-close", close), {
    element,
    get isOpen() {
      return !element.hidden;
    },
    open(target = "chartArea") {
      let view = host.view();
      !view || !selectedChart(view.state) || (element.hidden = false, shown = void 0, element.target = target, refresh(), element.shadowRoot?.querySelector("[data-chart-format-target]")?.focus());
    },
    close,
    refresh
  };
}

export { createChartFormatPane };
