import { XLSX_CHART_FILL_SLOT, workbookChartTheme, xlsxChartFormatSource, xlsxFillsTarget, xlsxSlotsFill } from './chunk-FIUHD3UQ.js';
import { openColorGrid } from './chunk-MWGU7545.js';
import { el, select, field, numberInput } from './chunk-WF4LZ3FD.js';
import './chunk-H3QEETLK.js';
import './chunk-TZ2VVY2T.js';
import './chunk-SYGHA7SR.js';
import './chunk-2TCULM42.js';
import { defineGallery } from './chunk-CKDVQ2AH.js';
import './chunk-U4YVPWTS.js';
import './chunk-TETCYCAV.js';
import { defineChartFormatPane, chartFormatTranslator, rangeControl, DEFAULT_CHART_TEXTURE } from './chunk-3XKF7JBA.js';
import './chunk-MZGVOHL4.js';
import './chunk-QHBIZZ3I.js';
import './chunk-7X42NJZ3.js';
import './chunk-4INH5I6K.js';
import './chunk-XGNGEFUC.js';
import './chunk-DHWAV7LQ.js';
import './chunk-MWREP5AP.js';
import './chunk-HN33O5PV.js';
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
import { parseChartFormatTargetKey, buildChartGradientDef as buildChartGradientDef$1 } from 'ooxml-core/chart';
import { chartView, createRefEvaluator, chartSpaceOf, workbookChartRangeNumbers, chartSeriesTransparencyPatch, chartSeriesTransparency, chartSeriesGradientPatch, chartSeriesSolidFillPatch, chartSeriesFillPatch, chartWithElementFills, chartElementTransparencyPatch, chartElementTransparency, chartElementGradientPatch, chartElementSolidFillPatch, chartElementFillPatch, chartElementFill, chartGradientStopTransparency } from 'ooxml-core/xlsx';
import { activeChart } from 'ooxml-core/xlsx/ui';
import { render } from 'lit';
import { RECT_GRADIENT_DIRECTIONS, withChartGradientDirection, rectGradientDirection, OFFICE_GRADIENT_PRESETS, officeGradientPresetId, resolveChartGradient, officeGradientPresetFill, resolveDrawingColor, drawingColorBrightness, drawingColorCss, sortGradientStops, buildChartGradientDef, chartGradientMarkup } from 'ooxml-core/drawingml';

function seriesFillBinding(selected) {
  return {
    commandId: "chart.format-series",
    key: selected,
    fill: (chart) => chart.series[selected()]?.fill,
    gradient: (view) => view.series[selected()]?.gradient,
    paint: (view) => view.series[selected()]?.color,
    rectangular: (chart) => chart.chartType === "bar" || chart.chartType === "column",
    color: (chart, color) => chartSeriesFillPatch(chart, selected(), color),
    solid: (chart) => chartSeriesSolidFillPatch(chart, selected()),
    edit: (chart, edit) => chartSeriesGradientPatch(chart, selected(), edit),
    transparency: (chart) => chartSeriesTransparency(chart, selected()),
    setTransparency: (chart, value) => chartSeriesTransparencyPatch(chart, selected(), value),
    preview: (chart, patch) => ({ ...chart, ...patch })
  };
}
function backgroundFillBinding(selected) {
  return {
    commandId: "chart.format-area",
    key: selected,
    fill: (chart) => chartElementFill(chart, selected()),
    gradient: (view) => view.appearance?.[selected()]?.gradient,
    paint: (view) => view.appearance?.[selected()]?.fillColor ?? (selected() === "chartArea" ? "#FFFFFF" : "none"),
    rectangular: () => true,
    color: (chart, color) => chartElementFillPatch(chart, selected(), color),
    solid: (chart) => chartElementSolidFillPatch(chart, selected()),
    edit: (chart, edit) => chartElementGradientPatch(chart, selected(), edit),
    transparency: (chart) => chartElementTransparency(chart, selected()),
    setTransparency: (chart, value) => chartElementTransparencyPatch(chart, selected(), value),
    preview: (chart, patch) => chartWithElementFills(chart, patch.elementFills ?? {})
  };
}
function createNumberRange(input, options) {
  let element = input.ownerDocument.createElement("div"), original, enabled = () => !input.disabled && (options.enabled?.() ?? true), cancel = () => {
    original !== void 0 && (input.value = original, original = void 0, options.onPreview?.(void 0), paint());
  }, paint = () => render(
    rangeControl({
      label: options.label(),
      value: input.valueAsNumber,
      valueText: input.value ? `${input.value}%` : "",
      min: Number(input.min),
      max: Number(input.max),
      step: Number(input.step) || 1,
      disabled: !enabled(),
      onInput: (value) => {
        !enabled() || !Number.isFinite(value) || (original ??= input.value, input.value = String(value), options.onPreview?.(value), paint());
      },
      onChange: () => {
        if (original === void 0) return;
        if (!enabled()) return cancel();
        let value = input.value;
        cancel(), input.value = value, input.dispatchEvent(new Event("change")), paint();
      }
    }),
    element
  );
  return element.addEventListener("pointercancel", cancel), element.addEventListener("keydown", (event) => {
    event.key === "Escape" && original !== void 0 && (event.preventDefault(), event.stopPropagation(), cancel());
  }), {
    element,
    cancel,
    refresh: () => {
      cancel(), paint();
    }
  };
}

// src/xlsx/chart-series-transparency.ts
function createSeriesTransparency(ctx, selected, binding = seriesFillBinding(selected)) {
  let element = el(ctx, "div"), input = numberInput(ctx, 0, 0, 100), row = field(ctx, "Transparency", input), unit = el(ctx, "span");
  unit.textContent = "%", row.append(unit);
  let range = createNumberRange(input, {
    label: () => ctx.t("Transparency"),
    enabled: () => ctx.commands.isEnabled(binding.commandId)
  });
  range.element.className = "xve-chart-series-range", element.append(row, range.element);
  let current, refresh = (chart) => {
    range.cancel(), current = chart;
    let value = chart ? binding.transparency(chart) : void 0;
    input.value = String(value ?? 0), input.disabled = value === void 0 || !ctx.commands.isEnabled(binding.commandId), row.querySelector("span").textContent = ctx.t("Transparency"), input.setAttribute("aria-label", ctx.t("Transparency")), range.refresh();
  };
  return input.addEventListener("change", () => {
    if (!current || input.disabled || !ctx.commands.isEnabled(binding.commandId))
      return refresh(current);
    if (!input.checkValidity() || !Number.isInteger(input.valueAsNumber))
      return ctx.toast(
        ctx.t("Enter a whole number from {min} to {max}.", { min: 0, max: 100 }),
        "warning"
      ), refresh(current);
    let found = activeChart(ctx);
    if (!found || found.chart !== current) return refresh(current);
    let patch = binding.setTransparency(current, input.valueAsNumber);
    patch && ctx.session()?.updateChart(ctx.activeSheet(), found.index, patch), refresh(found.chart);
  }), { element, refresh };
}
function createGradientStopTrack(doc) {
  let element = doc.createElement("div");
  element.className = "office-gradient-stop-track", element.setAttribute("role", "group");
  let style = doc.createElement("style");
  style.textContent = `.office-gradient-stop-track{position:relative;height:40px;margin:12px 7px}
.office-gradient-stop-paint{position:absolute;inset:3px 0 15px;border:1px solid var(--line,#aaa)}
.office-gradient-stop{position:absolute;top:0;width:14px;height:30px;padding:0;border:1px solid var(--line,#888);border-radius:2px;cursor:pointer;touch-action:none}
.office-gradient-stop[aria-pressed=true]{outline:2px solid var(--accent,#217346);outline-offset:2px}
.office-gradient-stop:focus-visible{outline:2px solid var(--accent,#217346);outline-offset:3px}
.office-gradient-stop:disabled{opacity:.5;cursor:default}`;
  let paint = doc.createElement("div");
  paint.className = "office-gradient-stop-paint";
  let current, drag, paintStops = (stops) => {
    paint.style.background = `linear-gradient(90deg,${sortGradientStops(stops).map((stop) => `${stop.color} ${stop.position}%`).join(",")})`;
  }, cancel = () => {
    if (!drag) return;
    let previous = drag;
    drag = void 0, paintStops(current.stops), element.querySelectorAll("button")[previous.index]?.style.setProperty("left", `calc(${previous.origin}% - 7px)`), current.onPreview?.(previous.index, void 0), element.hasPointerCapture?.(previous.pointer) && element.releasePointerCapture(previous.pointer);
  }, update = (options) => {
    cancel(), current = options, element.setAttribute("aria-label", options.label), paintStops(options.stops), element.replaceChildren(
      style,
      paint,
      ...options.stops.map((stop, index) => {
        let button = doc.createElement("button");
        return button.type = "button", button.className = "office-gradient-stop", button.disabled = options.disabled, button.setAttribute("aria-label", options.stopLabel(index)), button.setAttribute("aria-pressed", String(index === options.selected)), button.style.left = `calc(${stop.position}% - 7px)`, button.style.background = stop.color, button.addEventListener("click", () => {
          current.disabled || current.onSelect(index);
        }), button.addEventListener("keydown", (event) => {
          let next = event.key === "ArrowRight" ? index + 1 : event.key === "ArrowLeft" ? index - 1 : void 0;
          if (next === void 0 || current.disabled) return;
          event.preventDefault();
          let selected = Math.max(0, Math.min(current.stops.length - 1, next));
          current.onSelect(selected), element.querySelectorAll("button")[selected]?.focus();
        }), button;
      })
    );
  };
  element.addEventListener("pointerdown", (event) => {
    if (drag || !current || event.isPrimary === false || event.button !== 0 || current.disabled || !current.onMove)
      return;
    let button = event.target.closest("button"), index = Array.from(element.querySelectorAll("button")).indexOf(
      button
    );
    if (index < 0) return;
    event.preventDefault(), current.onSelect(index);
    let width = paint.getBoundingClientRect().width, origin = current.stops[index]?.position;
    if (!(!width || origin === void 0)) {
      drag = { pointer: event.pointerId, index, x: event.clientX, width, origin, value: origin };
      try {
        element.setPointerCapture?.(event.pointerId);
      } catch {
      }
      element.querySelectorAll("button")[index]?.focus();
    }
  }), element.addEventListener("pointermove", (event) => {
    if (!drag || event.pointerId !== drag.pointer || current.disabled) return;
    let value = Math.max(
      0,
      Math.min(100, Math.round(drag.origin + (event.clientX - drag.x) / drag.width * 100))
    );
    if (value === drag.value) return;
    drag.value = value, element.querySelectorAll("button")[drag.index]?.style.setProperty("left", `calc(${value}% - 7px)`), paintStops(
      current.stops.map(
        (stop, index) => index === drag.index ? { ...stop, position: value } : stop
      )
    ), current.onPreview?.(drag.index, value);
  }), element.addEventListener("pointerup", (event) => {
    if (!drag || event.pointerId !== drag.pointer) return;
    let previous = drag;
    cancel(), !current.disabled && element.isConnected && previous.value !== previous.origin && current.onMove?.(previous.index, previous.value);
  });
  for (let name of ["pointercancel", "lostpointercapture"])
    element.addEventListener(name, (event) => {
      drag?.pointer === event.pointerId && cancel();
    });
  return element.addEventListener("keydown", (event) => {
    event.key === "Escape" && drag && (event.preventDefault(), event.stopPropagation(), cancel());
  }), {
    element,
    update,
    cancel,
    preview: (stops) => {
      paintStops(stops);
      let buttons = element.querySelectorAll("button");
      stops.forEach((stop, index) => {
        let button = buttons[index];
        button && (button.style.left = `calc(${stop.position}% - 7px)`, button.style.background = stop.color);
      });
    }
  };
}
function gradientGalleryPreview(id, fill) {
  let def = buildChartGradientDef(id, fill, { width: 38, height: 38, shape: "rect" });
  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 40 40"><defs>${chartGradientMarkup(def)}</defs><rect x="1" y="1" width="38" height="38" fill="url(#${def.id})" stroke="#999"/></svg>`;
}

// src/form/gradient-direction-gallery.ts
var DIRECTIONS = [
  [0, "Linear Right"],
  [45, "Linear Diagonal - Bottom Right"],
  [90, "Linear Down"],
  [135, "Linear Diagonal - Bottom Left"],
  [180, "Linear Left"],
  [225, "Linear Diagonal - Top Left"],
  [270, "Linear Up"],
  [315, "Linear Diagonal - Top Right"]
], sequence = 0;
function createGradientDirectionGallery(doc) {
  let prefix = `office-gradient-direction-${++sequence}`;
  defineGallery(doc.defaultView?.customElements);
  let element = doc.createElement("office-ui-gallery"), current;
  return element.addEventListener("office-gallery-pick", (event) => {
    let id = event.detail.itemId;
    if (["rect", "circle", "shape"].includes(current?.gradient.path ?? "")) {
      let direction2 = RECT_GRADIENT_DIRECTIONS.find((direction3) => direction3.id === id);
      direction2 && current && !current.disabled && (current.onPathPick ? current.onPathPick(direction2.id) : current.gradient.path === "rect" && current.onRectPick?.(direction2.id));
      return;
    }
    let direction = DIRECTIONS.find(([angle]) => String(angle) === id);
    direction && current && !current.disabled && current.onPick(direction[0]);
  }), {
    element,
    update: (options) => {
      current = options, options.disabled && (element.open = false);
      let items = ["rect", "circle", "shape"].includes(options.gradient.path ?? "") ? RECT_GRADIENT_DIRECTIONS.map(({ id, label }) => ({
        id,
        label: options.translate(label),
        applied: rectGradientDirection(options.gradient.fillToRect) === id,
        preview: gradientGalleryPreview(
          `${prefix}-${id}`,
          withChartGradientDirection(options.gradient, id)
        )
      })) : DIRECTIONS.map(([angle, label]) => ({
        id: String(angle),
        label: options.translate(label),
        applied: options.gradient.angle === angle,
        preview: gradientGalleryPreview(`${prefix}-${angle}`, {
          ...options.gradient,
          type: "linear",
          angle
        })
      }));
      element.state = {
        id: "gradient-direction",
        label: options.label,
        moreLabel: options.label,
        disabled: options.disabled,
        sections: [
          {
            columns: 4,
            tileWidth: 44,
            tileHeight: 44,
            items
          }
        ]
      };
    },
    close: () => {
      element.open = false;
    }
  };
}
var sequence2 = 0;
function createGradientPresetGallery(doc) {
  let prefix = `office-gradient-preset-${++sequence2}`;
  defineGallery(doc.defaultView?.customElements);
  let element = doc.createElement("office-ui-gallery"), current;
  return element.addEventListener("office-gallery-pick", (event) => {
    let id = event.detail.itemId, preset = OFFICE_GRADIENT_PRESETS.find((preset2) => String(preset2.id) === id);
    preset && current && !current.disabled && current.onPick(preset.id);
  }), {
    element,
    close: () => {
      element.open = false;
    },
    update(options) {
      current = options, options.disabled && (element.open = false);
      let selected = officeGradientPresetId(options.fill);
      element.state = {
        id: "gradient-presets",
        label: options.label,
        moreLabel: options.label,
        disabled: options.disabled,
        sections: [
          {
            columns: 6,
            tileWidth: 40,
            tileHeight: 40,
            items: OFFICE_GRADIENT_PRESETS.map((preset) => ({
              id: String(preset.id),
              label: options.translate(preset.label),
              applied: preset.id === selected,
              preview: gradientGalleryPreview(
                `${prefix}-${preset.id}`,
                resolveChartGradient(
                  officeGradientPresetFill(preset.id),
                  (color) => resolveDrawingColor(color)
                )
              )
            }))
          }
        ]
      };
    }
  };
}

// src/xlsx/chart-series-gradient-type.ts
function createGradientTypeField(ctx, onPick) {
  let input = select(ctx, [
    ["linear", "Linear"],
    ["circle", "Radial"],
    ["rect", "Rectangular"],
    ["shape", "Path"]
  ]);
  input.options[1].disabled = true, input.options[3].disabled = true;
  let other = el(ctx, "option");
  other.value = "unsupported", other.disabled = true, input.append(other);
  let element = field(ctx, "Type", input);
  return input.addEventListener("change", () => {
    !input.disabled && !input.selectedOptions[0]?.disabled && ["linear", "rect", "circle", "shape"].includes(input.value) && onPick(input.value);
  }), {
    element,
    refresh(fill, disabled, rectangularMarks = false) {
      input.options[1].disabled = input.options[3].disabled = !rectangularMarks, element.querySelector("span").textContent = ctx.t("Type"), input.setAttribute("aria-label", ctx.t("Type"));
      let linearLabel = ctx.t("Linear gradient");
      input.options[0].textContent = linearLabel === "Linear gradient" ? "Linear" : linearLabel, input.options[1].textContent = ctx.t("Radial"), input.options[2].textContent = ctx.t("Rectangular"), input.options[3].textContent = ctx.t("Path"), other.textContent = ctx.t("Imported gradient type"), input.value = fill.path ? ["rect", "circle", "shape"].includes(fill.path) ? fill.path : "unsupported" : "linear", other.hidden = input.value !== "unsupported", input.disabled = disabled;
    }
  };
}
function createChartGradientPreview(root, drawing, series, gradient) {
  let target = typeof series == "number" ? `s${series}` : series, nodes = Array.from(
    root.querySelectorAll(
      `.xg-obj[data-index="${drawing}"] :is(linearGradient,radialGradient,pattern)[id$="-${target}"]`
    )
  ), originals = nodes.map((node) => ({
    node,
    children: Array.from(node.childNodes).map((child) => child.cloneNode(true))
  })), paint = (fill) => {
    let bounds = nodes.some((node) => node.localName === "pattern") ? { width: 1, height: 1, shape: "rect" } : void 0, def = buildChartGradientDef$1("preview", fill, bounds);
    for (let node of nodes)
      if (node.isConnected) {
        if (def.kind === "rectPath") {
          let image = node.ownerDocument.createElementNS("http://www.w3.org/2000/svg", "image");
          image.setAttribute("href", def.href), image.setAttribute("width", "1"), image.setAttribute("height", "1"), image.setAttribute("preserveAspectRatio", "none"), node.replaceChildren(image);
          continue;
        }
        node.replaceChildren(
          ...def.stops.map((stop) => {
            let element = node.ownerDocument.createElementNS("http://www.w3.org/2000/svg", "stop");
            return element.setAttribute("offset", String(stop.offset)), element.setAttribute("stop-color", stop.color), element.setAttribute("stop-opacity", String(stop.opacity ?? 1)), element;
          })
        );
      }
  };
  return {
    paint,
    position(index, position) {
      paint({
        ...gradient,
        stops: gradient.stops.map((stop, i) => i === index ? { ...stop, position } : stop)
      });
    },
    restore() {
      for (let { node, children } of originals)
        node.isConnected && node.replaceChildren(...children);
    }
  };
}
function seriesRangePreview(ctx, chart, view, series, stop, drawing, track, color, valid, binding) {
  let gradient = binding.gradient(view), book = ctx.workbook(), sheet = ctx.activeSheet(), preview, strip = (fill) => {
    track.preview(
      fill.stops.map((item) => ({
        position: item.position,
        color: drawingColorCss({ hex: item.color, alpha: item.opacity ?? 1, unapplied: [] })
      }))
    ), color.style.setProperty("--series-fill", fill.stops[stop]?.color ?? "transparent");
  };
  return (property, value) => {
    if (value === void 0) {
      preview?.restore(), preview = void 0, valid() && gradient && strip(gradient);
      return;
    }
    if (!valid() || !book || !gradient || ctx.workbook() !== book || ctx.activeSheet() !== sheet || !ctx.commands.isEnabled(binding.commandId))
      return;
    let result = binding.edit(chart, {
      kind: "stop",
      index: stop,
      [property]: value
    }), paint = result ? binding.gradient(
      chartView(
        book,
        sheet,
        binding.preview(chart, result.patch),
        createRefEvaluator(book, ctx.session()?.calc, { sheet })
      )
    ) : gradient;
    paint && (preview ??= createChartGradientPreview(ctx.root, drawing, series, gradient), preview.paint(paint), strip(paint));
  };
}

// src/xlsx/chart-series-gradient.ts
function createSeriesGradient(ctx, selected, binding = seriesFillBinding(selected)) {
  let element = el(ctx, "div", "xve-chart-series-gradient"), angle = numberInput(ctx, 90, 0, 360), position = numberInput(ctx, 0, 0, 100), transparency = numberInput(ctx, 0, 0, 100), brightness = numberInput(ctx, 0, -100, 100), color = el(ctx, "button", "xve-input xve-chart-series-color");
  color.type = "button";
  let track = createGradientStopTrack(element.ownerDocument), direction = createGradientDirectionGallery(element.ownerDocument), preset = createGradientPresetGallery(element.ownerDocument), presetRow = field(ctx, "Preset gradients", preset.element), type = createGradientTypeField(ctx, (type2) => {
    direction.close(), apply({ kind: "geometry", type: type2 });
  }), rows = [
    [field(ctx, "Angle", angle), angle, "Angle"],
    [field(ctx, "Color", color), color, "Color"],
    [field(ctx, "Position", position), position, "Position"],
    [field(ctx, "Brightness", brightness), brightness, "Brightness"],
    [field(ctx, "Transparency", transparency), transparency, "Transparency"]
  ];
  for (let [row, , label] of rows.filter(([, input]) => input !== color)) {
    let unit = el(ctx, "span");
    unit.textContent = label === "Angle" ? "\xB0" : "%", row.append(unit);
  }
  let buttons = el(ctx, "div", "xve-chart-gradient-buttons"), selector = el(ctx, "div", "xve-chart-gradient-selector"), add = el(ctx, "button", "xve-button");
  add.type = "button";
  let remove = el(ctx, "button", "xve-button");
  remove.type = "button", buttons.append(add, remove), selector.append(track.element, buttons);
  let directionRow = field(ctx, "Direction", direction.element), previewRange, ranges = /* @__PURE__ */ new Map();
  for (let [property, input] of [
    ["position", position],
    ["brightness", brightness],
    ["transparency", transparency]
  ]) {
    let range = createNumberRange(input, {
      label: () => input.getAttribute("aria-label") ?? "",
      enabled: () => {
        let fill = current && binding.fill(current);
        return ctx.commands.isEnabled(binding.commandId) && fill?.kind === "gradient" && fill.stops.length === (model && binding.gradient(model)?.stops.length);
      },
      onPreview: (value) => {
        if (value !== void 0)
          for (let other of ranges.values()) other !== range && other.cancel();
        previewRange?.(property, value);
      }
    });
    range.element.className = "xve-chart-series-range", ranges.set(input, range);
  }
  element.append(
    presetRow,
    type.element,
    directionRow,
    rows[0][0],
    selector,
    ...rows.slice(1).flatMap(([row, input]) => {
      let range = ranges.get(input);
      return range ? [row, range.element] : [row];
    })
  );
  let current, model, stopIndex = 0, seriesIndex = -1, drawingIndex = -1, shownBook = ctx.workbook(), shownSheet = -1, shownPath, apply = (edit) => {
    if (!current || !ctx.commands.isEnabled(binding.commandId)) return;
    let found = activeChart(ctx);
    if (!found || found.chart !== current) return;
    let result = binding.edit(current, edit);
    result && (edit.kind !== "angle" && edit.kind !== "geometry" && (stopIndex = result.stopIndex), ctx.session()?.updateChart(ctx.activeSheet(), found.index, result.patch));
  }, refresh = (chart, view) => {
    track.cancel();
    for (let range of ranges.values()) range.cancel();
    previewRange = void 0;
    let nextDrawing = activeChart(ctx)?.index ?? -1;
    (seriesIndex !== binding.key() || drawingIndex !== nextDrawing || shownBook !== ctx.workbook() || shownSheet !== ctx.activeSheet()) && (stopIndex = 0, direction.close(), preset.close()), shownBook = ctx.workbook(), shownSheet = ctx.activeSheet(), seriesIndex = binding.key(), drawingIndex = nextDrawing, current = chart, model = view;
    let fill = chart && binding.fill(chart);
    if (element.hidden = fill?.kind !== "gradient", fill?.kind !== "gradient") {
      direction.close(), preset.close();
      return;
    }
    stopIndex = Math.max(0, Math.min(stopIndex, fill.stops.length - 1));
    let disabled = !ctx.commands.isEnabled(binding.commandId);
    presetRow.querySelector("span").textContent = ctx.t("Preset gradients"), preset.update({
      fill,
      disabled,
      label: ctx.t("Preset gradients"),
      translate: ctx.t,
      onPick: (id) => apply({ kind: "preset", id })
    });
    let rectangularMarks = !!chart && binding.rectangular(chart);
    type.refresh(fill, disabled, rectangularMarks), shownPath !== fill.path && direction.close(), shownPath = fill.path, angle.value = String(fill.angle ?? 90), angle.disabled = disabled || !!fill.path, position.value = String(fill.stops[stopIndex]?.position ?? 0), transparency.value = String(chartGradientStopTransparency(fill, stopIndex));
    let stopColor = fill.stops[stopIndex]?.color, stopBrightness = stopColor && drawingColorBrightness(stopColor);
    brightness.value = stopBrightness === void 0 ? "" : String(stopBrightness), position.disabled = transparency.disabled = color.disabled = brightness.disabled = disabled || !fill.stops.length;
    let stops = (view && binding.gradient(view)?.stops) ?? [];
    directionRow.querySelector("span").textContent = ctx.t("Direction"), direction.update({
      gradient: (view && binding.gradient(view)) ?? { type: "linear", stops: [] },
      disabled: disabled || !!fill.path && fill.path !== "rect" && !(rectangularMarks && ["circle", "shape"].includes(fill.path)),
      label: ctx.t("Direction"),
      translate: ctx.t,
      onPick: (value) => apply({ kind: "angle", value }),
      onRectPick: (direction2) => apply({ kind: "geometry", type: "rect", direction: direction2 }),
      onPathPick: (direction2) => {
        (fill.path === "rect" || fill.path === "circle" || fill.path === "shape") && apply({ kind: "geometry", type: fill.path, direction: direction2 });
      }
    }), brightness.disabled ||= stopBrightness === void 0;
    let previewSeries = binding.key(), previewStop = stopIndex;
    chart && view && (previewRange = seriesRangePreview(
      ctx,
      chart,
      view,
      previewSeries,
      previewStop,
      drawingIndex,
      track,
      color,
      () => current === chart && binding.key() === previewSeries && stopIndex === previewStop && binding.fill(chart) === fill,
      binding
    )), color.style.setProperty("--series-fill", stops[stopIndex]?.color ?? "transparent");
    let preview, gradient = view && binding.gradient(view);
    track.update({
      stops: stops.map((stop) => ({
        position: stop.position,
        color: drawingColorCss({ hex: stop.color, alpha: stop.opacity ?? 1, unapplied: [] })
      })),
      selected: stopIndex,
      disabled: disabled || stops.length !== fill.stops.length,
      label: ctx.t("Gradient stops"),
      stopLabel: (index) => ctx.t("Gradient stop {index}", { index: index + 1 }),
      onSelect: (index) => {
        stopIndex = index, refresh(current, model);
      },
      onMove: (index, position2) => apply({ kind: "stop", index, position: position2 }),
      onPreview: (index, value) => {
        value === void 0 && (preview?.restore(), preview = void 0), !(current !== chart || chart && binding.fill(chart) !== fill) && (position.value = String(value ?? fill.stops[index]?.position ?? 0), value !== void 0 && gradient && (preview ??= createChartGradientPreview(ctx.root, drawingIndex, binding.key(), gradient), preview.position(index, value)));
      }
    }), add.disabled = disabled || !fill.stops.length, remove.disabled = disabled || fill.stops.length <= 2, add.textContent = "+", remove.textContent = "\u2212", add.setAttribute("aria-label", ctx.t("Add gradient stop")), remove.setAttribute("aria-label", ctx.t("Remove gradient stop"));
    for (let [row, input, label] of rows)
      row.querySelector("span").textContent = ctx.t(label), input.setAttribute("aria-label", ctx.t(label));
    for (let range of ranges.values()) range.refresh();
  };
  for (let [input, property] of [
    [angle, "angle"],
    [position, "position"],
    [transparency, "transparency"],
    [brightness, "brightness"]
  ])
    input.addEventListener("change", () => {
      if (input.disabled || !ctx.commands.isEnabled(binding.commandId))
        return refresh(current, model);
      let value = input.valueAsNumber;
      if (!Number.isFinite(value) || !input.checkValidity())
        return ctx.toast(
          ctx.t("Enter a whole number from {min} to {max}.", { min: input.min, max: input.max }),
          "warning"
        ), refresh(current, model);
      apply(
        property === "angle" ? { kind: "angle", value } : { kind: "stop", index: stopIndex, [property]: value }
      );
    });
  return add.addEventListener("click", () => {
    add.disabled || apply({ kind: "add", index: stopIndex });
  }), remove.addEventListener("click", () => {
    remove.disabled || apply({ kind: "remove", index: stopIndex });
  }), color.addEventListener("click", () => {
    if (color.disabled || !ctx.commands.isEnabled(binding.commandId)) return;
    let chart = current, series = binding.key(), index = stopIndex, book = ctx.workbook();
    openColorGrid(
      color,
      (choice) => {
        choice && current === chart && binding.key() === series && stopIndex === index && ctx.workbook() === book && apply({ kind: "stop", index, color: choice });
      },
      { t: ctx.t, ...book ? { theme: book.theme } : {} }
    );
  }), { element, refresh, create: () => apply({ kind: "create" }) };
}

// src/xlsx/chart-series-fill.ts
function createSeriesFill(ctx, selected, binding = seriesFillBinding(selected)) {
  let element = el(ctx, "div", "xve-chart-series-fill"), heading = el(ctx, "h3"), kind = select(ctx, []), kindField = field(ctx, "Fill", kind), color = el(ctx, "button", "xve-input xve-chart-series-color");
  color.type = "button";
  let colorField = field(ctx, "Color", color), transparency = createSeriesTransparency(ctx, selected, binding), gradient = createSeriesGradient(ctx, selected, binding);
  element.append(heading, kindField, colorField, transparency.element, gradient.element);
  let current, apply = (value) => {
    if (!current || !ctx.commands.isEnabled(binding.commandId)) return;
    let found = activeChart(ctx);
    if (!found || found.chart !== current) return;
    let patch = binding.color(current, value);
    patch && ctx.session()?.updateChart(ctx.activeSheet(), found.index, patch);
  };
  return kind.addEventListener("change", () => {
    if (kind.value === "none") apply(null);
    else if (kind.value === "pattern") {
      if (!current || !ctx.commands.isEnabled(binding.commandId)) return;
      let found = activeChart(ctx);
      if (!found || found.chart !== current) return;
      let key = binding.key();
      ctx.session()?.editChart(ctx.activeSheet(), found.index, {
        op: "pattern",
        target: typeof key == "number" ? { kind: "series", seriesIndex: key } : { kind: key },
        edit: {}
      });
    } else if (kind.value === "picture") {
      if (!current || !ctx.commands.isEnabled(binding.commandId)) return;
      let found = activeChart(ctx);
      if (!found || found.chart !== current) return;
      let key = binding.key();
      ctx.session()?.editChart(ctx.activeSheet(), found.index, {
        op: "picture",
        target: typeof key == "number" ? { kind: "series", seriesIndex: key } : { kind: key },
        edit: { src: DEFAULT_CHART_TEXTURE, tile: true }
      });
    } else if (kind.value === "gradient") gradient.create();
    else if (kind.value === "solid") {
      if (!current || !ctx.commands.isEnabled(binding.commandId)) return;
      let found = activeChart(ctx);
      if (!found || found.chart !== current) return;
      let patch = binding.solid(current);
      patch && ctx.session()?.updateChart(ctx.activeSheet(), found.index, patch);
    }
  }), color.addEventListener("click", () => {
    if (!current || !ctx.commands.isEnabled(binding.commandId)) return;
    let chart = current, index = binding.key(), workbook = ctx.workbook();
    openColorGrid(
      color,
      (choice) => {
        current === chart && ctx.workbook() === workbook && binding.key() === index && choice && apply(choice);
      },
      { t: ctx.t, ...workbook ? { theme: workbook.theme } : {} }
    );
  }), { element, refresh: (chart, model) => {
    current = chart, transparency.refresh(chart), gradient.refresh(chart, model);
    let fill = chart && binding.fill(chart), value = fill?.kind === "none" ? "none" : fill?.kind === "gradient" || fill?.kind === "picture" ? fill.kind : fill && fill.kind !== "solid" ? "imported" : "solid", entries = [
      ["none", "No fill"],
      ["solid", "Solid fill"],
      ["gradient", "Gradient fill"],
      ["pattern", "Pattern fill"],
      ["picture", "Picture or texture fill"]
    ];
    value === "imported" && entries.push(["imported", "Imported fill"]), kind.replaceChildren(
      ...entries.map(([key, label]) => {
        let option = el(ctx, "option");
        return option.value = key, option.textContent = key === "pattern" || key === "picture" ? chartFormatTranslator(ctx.locale())(`chartFormat.fill.${key}`) : ctx.t(label), option.disabled = key === "imported", option;
      })
    ), kind.value = value, colorField.hidden = value !== "solid", transparency.element.hidden = value !== "solid", kind.disabled = !chart || !ctx.commands.isEnabled(binding.commandId), color.disabled = kind.disabled || value !== "solid";
    let paint = model && binding.paint(model);
    color.style.setProperty("--series-fill", paint && paint !== "none" ? paint : "transparent"), heading.textContent = ctx.t("Fill");
    for (let [row, control, label] of [
      [kindField, kind, "Fill"],
      [colorField, color, "Color"]
    ])
      row.querySelector("span").textContent = ctx.t(label), control.setAttribute("aria-label", ctx.t(label));
  } };
}

// src/xlsx/chart-format-pane.ts
var BACKGROUNDS = ["chartArea", "plotArea", "title", "legend"], englishKey = (fallback) => fallback.replace(/\{\{(\w+)\}\}/gu, "{$1}"), SPACING = {
  "series.gapWidth": [0, 500],
  "series.overlap": [-100, 100],
  "series.firstSliceAngle": [0, 360],
  "series.holeSize": [10, 90]
};
function createChartFormatPane(ctx) {
  let doc = ctx.host.ownerDocument;
  defineChartFormatPane(doc.defaultView?.customElements);
  let element = doc.createElement("office-ui-chart-format-pane");
  element.className = "xve-chart-series-pane", element.hidden = true;
  let target = "chartArea", seriesIndex = 0, part = "chartArea", seriesFill = createSeriesFill(ctx, () => seriesIndex), backgroundFill = createSeriesFill(
    ctx,
    () => 0,
    backgroundFillBinding(() => part)
  );
  for (let fill of [seriesFill, backgroundFill])
    fill.element.slot = XLSX_CHART_FILL_SLOT, fill.element.querySelector("h3")?.setAttribute("hidden", "");
  let parsed = () => parseChartFormatTargetKey(target), isSeries = () => parsed()?.kind === "series", commandId = () => isSeries() ? "chart.format-series" : "chart.format-area", close = () => {
    seriesFill.refresh(void 0, void 0), backgroundFill.refresh(void 0, void 0), element.hidden = true, ctx.grid()?.focus();
  }, refresh = () => {
    if (element.hidden) return;
    let found = activeChart(ctx), book = ctx.workbook();
    if (!found || !book) {
      close();
      return;
    }
    let view = chartView(
      book,
      ctx.activeSheet(),
      found.chart,
      createRefEvaluator(book, ctx.session()?.calc, { sheet: ctx.activeSheet() })
    ), space = chartSpaceOf(book, found.chart), theme = workbookChartTheme(book), listed = xlsxChartFormatSource(found.chart, space, theme, void 0);
    listed.targets.some((option) => option.key === target) || (target = "chartArea");
    let selected = parsed();
    seriesIndex = selected?.kind === "series" ? selected.seriesIndex : 0, part = BACKGROUNDS.includes(target) ? target : "chartArea";
    let slotted = selected !== void 0 && xlsxFillsTarget(selected) && xlsxSlotsFill(listed.element(selected).fill.kind), [active, idle] = isSeries() ? [seriesFill, backgroundFill] : [backgroundFill, seriesFill];
    idle.refresh(void 0, void 0), idle.element.remove(), slotted ? (active.element.parentNode !== element && element.append(active.element), active.refresh(found.chart, view)) : (active.refresh(void 0, void 0), active.element.remove());
    let sheet = book.sheets[ctx.activeSheet()];
    element.source = xlsxChartFormatSource(
      found.chart,
      space,
      theme,
      selected,
      sheet && workbookChartRangeNumbers(book, sheet)
    ), element.target = target, element.disabled = !ctx.commands.isEnabled(commandId());
  };
  element.addEventListener("office-chart-format-target", (event) => {
    target = event.detail.target, refresh();
  }), element.addEventListener("office-chart-format-close", close), element.addEventListener("office-chart-format-edit", (event) => {
    let { field: field2, intent } = event.detail;
    if (!ctx.commands.isEnabled(commandId())) return refresh();
    let range = SPACING[field2], found = activeChart(ctx);
    if (!intent || !found)
      return range && ctx.toast(
        ctx.t("Enter a whole number from {min} to {max}.", { min: range[0], max: range[1] }),
        "warning"
      ), refresh();
    try {
      ctx.session()?.editChart(ctx.activeSheet(), found.index, intent);
    } catch (error) {
      if (!(error instanceof RangeError)) throw error;
      ctx.toast(ctx.t("This chart element cannot take that setting."), "warning");
    }
    refresh();
  });
  let relocalize = () => {
    element.locale = ctx.locale(), element.translateLabel = (key, params, fallback) => {
      let english = englishKey(fallback ?? key), own = ctx.t(english, params);
      return own === english ? key : own;
    }, refresh();
  }, open = (focus) => {
    ctx.commands.isEnabled(commandId()) && (element.hidden = false, refresh(), element.shadowRoot?.querySelector(focus)?.focus());
  }, openArea = (arg) => {
    target = typeof arg == "string" && BACKGROUNDS.includes(arg) ? arg : "chartArea", open("[data-chart-format-target]");
  }, openSeries = (arg) => {
    let found = activeChart(ctx);
    target = `series:${typeof arg == "number" && Number.isInteger(arg) && found?.chart.series[arg] ? arg : 0}`, open('[data-chart-format-field="series.overlap"] input');
  }, openTarget = (arg) => {
    target = typeof arg == "string" && parseChartFormatTargetKey(arg) ? arg : "chartArea", open("[data-chart-format-target]");
  };
  return relocalize(), { element, refresh, relocalize, openArea, openSeries, openTarget };
}

export { createChartFormatPane };
