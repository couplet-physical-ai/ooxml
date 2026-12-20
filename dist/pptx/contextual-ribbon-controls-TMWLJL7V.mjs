import { renderMediaControls } from './chunk-JYPI7I72.mjs';
import { shouldShowAccessibilitySection, quarterTurnPatch, chartElementItems, applyChartElementToggle, SMARTART_NODE_COMMANDS, buildRibbonGallery, applyRibbonGalleryItem, MIN_ELEMENT_SIZE, presetShapeSections, shapeGalleryItem } from './chunk-CYGGYZUG.mjs';
import './chunk-4P3ZI4RJ.mjs';
import './chunk-MPAGKGIO.mjs';
import './chunk-IEDQRPN3.mjs';
import './chunk-HNJKP3OP.mjs';
import { insertDialogText } from './chunk-6DMH3WXC.mjs';
import './chunk-VUL3RJJR.mjs';
import './chunk-DR6UF2LR.mjs';
import './chunk-BTTTFDZY.mjs';
import './chunk-SC6PWKD6.mjs';
import './chunk-YHPDOBDI.mjs';
import { defineMenuButton, defineMenuItem } from './chunk-IRNPFMKV.mjs';
import './chunk-FAW74UET.mjs';
import './chunk-VO6GJIPW.mjs';
import './chunk-7OUEDJSN.mjs';
import { canInteractWithElement } from './chunk-X6TKO7DN.mjs';
import './chunk-SMSCEGAE.mjs';
import './chunk-PRLI7KST.mjs';
import './chunk-URZGBAH5.mjs';
import './chunk-MENDPAXT.mjs';
import './chunk-VQJFX45U.mjs';
import './chunk-G5NEBI7N.mjs';
import './chunk-RR4BYLJX.mjs';
import './chunk-DQJVHXLR.mjs';
import './chunk-PEDGPFLR.mjs';
import { nothing, html } from 'lit';
import { shapeSelectionDimension } from 'ooxml-core/pptx/editor/render/element-operations';
import { findDiagramShapeIndex, patchDiagramShape, setDiagramNodeStyle } from 'ooxml-core/diagram';

var elements = {
  title: ["pptx.chart.designTitle", "Chart Title"],
  legend: ["pptx.chart.designLegend", "Legend"],
  gridlines: ["pptx.chart.designGridlines", "Gridlines"],
  dataLabels: ["pptx.chart.designLabels", "Data Labels"],
  axes: ["pptx.chart.quickAxes", "Axes"],
  axisTitles: ["pptx.chart.quickAxisTitles", "Axis Titles"]
};
function renderChartDesignControls(context, fields, chart) {
  const { group, state } = context;
  const { text, patch, available, unavailable } = fields;
  const data = chart.chartData;
  const ids = state.selectedIds;
  const editable = available && canInteractWithElement(chart, "drilldown") && (!ids?.length || ids.length === 1 && ids[0] === chart.id);
  const reason = !editable ? unavailable : !data ? text("pptx.chart.noEditableData", "This chart has no editable data.") : void 0;
  const commit = (next) => {
    if (!reason && next !== data) patch({ chartData: next });
  };
  if (group === "chartDesign.chartLayouts") {
    const registry = context.host.ownerDocument.defaultView?.customElements;
    defineMenuButton(registry);
    defineMenuItem(registry);
    const label = text("pptx.chart.addElement", "Add Chart Element");
    const items = data ? chartElementItems(data) : [];
    return html`<office-ui-menu-button
			data-ribbon-control="chartDesign.chartLayouts.addChartElement"
			label=${label}
			variant="stacked"
			icon="pptx:chart"
			title=${reason ?? label}
			?disabled=${!!reason}
			@office-command=${(event) => {
      const item = items.find((entry) => entry.key === event.detail.command);
      if (!item || !data || reason) return;
      const next = applyChartElementToggle(data, item.key, !item.checked);
      if (item.key === "title" && !item.checked && !next.title)
        next.title = text(...elements.title);
      commit(next);
    }}
			>${items.map(
      (item) => html`<office-ui-menu-item
						command=${item.key}
						label=${text(...elements[item.key])}
						checked=${String(item.checked)}
					></office-ui-menu-item>`
    )}</office-ui-menu-button
		>`;
  }
  const button = (action, label, icon) => {
    const disabled = reason ?? (action === "changeChartType" && !canInteractWithElement(chart, "changeShapeType") ? unavailable : void 0);
    return html`<pptx-ui-ribbon-command
			data-ribbon-control=${`${group}.${action}`}
			label=${label}
			icon=${icon}
			title=${disabled ?? label}
			?disabled=${!!disabled}
			aria-description=${disabled ?? nothing}
			@command-request=${async () => {
      if (disabled || !data) return;
      const signal = context.begin();
      const { openChartDesignDialog } = await import('./chart-design-dialog-V6IOQMPN.mjs');
      if (signal.aborted) return;
      openChartDesignDialog(context, signal, action, label, fields, data, commit);
    }}
		></pptx-ui-ribbon-command>`;
  };
  if (group === "chartDesign.type")
    return button("changeChartType", text("pptx.chart.changeType", "Change Chart Type"), "chart");
  return html`${button("selectData", text("pptx.chart.selectData", "Select Data"), "table")}
	${button("editData", text("pptx.chart.editData", "Edit Data"), "pencil")}`;
}
var MAX_ELEMENT_SIZE = 9600;
function renderShapeSizeControls(context, fields, element) {
  const { text, number, patch, unavailable } = fields;
  const { selectedIds, slides, slideIndex, updateSlides } = context.state;
  const ids = selectedIds?.length ? selectedIds : [element.id];
  const multiple = ids.length > 1;
  const slide = slideIndex === void 0 ? void 0 : slides?.[slideIndex];
  const elements2 = multiple ? updateSlides && slide?.elements : [element];
  const dimension = (axis, label) => {
    const control = elements2 && ids.includes(element.id) ? shapeSelectionDimension(elements2, ids, axis, MAX_ELEMENT_SIZE) : void 0;
    return number(
      axis,
      label,
      control ? control.value : element[axis],
      control?.min ?? MIN_ELEMENT_SIZE,
      control?.max ?? MAX_ELEMENT_SIZE,
      "any",
      (value) => {
        if (!control) return;
        const changes = control.patches(value);
        if (!changes.size) return;
        if (!multiple) {
          patch(changes.get(element.id));
          return;
        }
        if (!slide || slideIndex === void 0 || !updateSlides) return;
        updateSlides((current) => {
          const active = current[slideIndex];
          if (!active || active.id !== slide.id) return current;
          const patches = active.elements === slide.elements ? changes : shapeSelectionDimension(active.elements, ids, axis, MAX_ELEMENT_SIZE)?.patches(
            value
          );
          if (!patches?.size) return current;
          const next = current.slice();
          next[slideIndex] = {
            ...active,
            elements: active.elements.map((item) => {
              const size = patches.get(item.id);
              return size ? { ...item, ...size } : item;
            })
          };
          return next;
        });
      },
      control ? void 0 : unavailable
    );
  };
  return html`${dimension("height", text("pptx.arrange.height", "Height"))}
	${dimension("width", text("pptx.arrange.width", "Width"))}`;
}

// src/pptx/render/ribbon-galleries/smartart-format-gallery.ts
function smartArtStyleContext(node, drawing, themeColorMap) {
  const element = node && drawing ? {
    type: "shape",
    id: node.id,
    x: drawing.x,
    y: drawing.y,
    width: drawing.width,
    height: drawing.height,
    shapeType: drawing.shapeType ?? "rect",
    text: node.text,
    textStyle: { color: node.style?.fontColor ?? drawing.fontColor },
    textSegments: drawing.textSegments?.length ? drawing.textSegments : [{ text: node.text, style: { color: node.style?.fontColor ?? drawing.fontColor } }],
    shapeStyle: {
      fillColor: node.style?.fillColor ?? drawing.fillColor,
      strokeColor: node.style?.lineColor ?? drawing.strokeColor,
      strokeWidth: drawing.strokeWidth,
      fillOpacity: drawing.fillOpacity
    }
  } : null;
  return { element, ...themeColorMap && { themeColorMap } };
}
function smartArtShapeGallery(shapeType) {
  return {
    id: "cropToShape",
    labelKey: "pptx.mediaRibbon.changeShape",
    label: "Change Shape",
    sections: presetShapeSections(shapeType),
    disabled: shapeType === void 0
  };
}
function smartArtStylePick(id, itemId, context) {
  const result = applyRibbonGalleryItem(id, itemId, context);
  if (result?.kind !== "element") return;
  const patch = result.patch;
  if (id === "wordArtStyles") {
    return {
      style: { fontColor: patch.textStyle?.color },
      drawing: {
        fontColor: patch.textStyle?.color,
        textSegments: patch.textSegments?.map((segment) => ({
          ...segment,
          style: { ...segment.style, runPropertiesXml: void 0 }
        })),
        text3d: patch.textStyle?.text3d
      }
    };
  }
  const shape = patch.shapeStyle;
  if (!shape) return;
  const fillColor = shape.fillMode === "none" ? void 0 : shape.fillColor;
  const strokeColor = shape.strokeColor === "transparent" ? "none" : shape.strokeColor;
  const fontColor = patch.textSegments?.find((segment) => !segment.isParagraphBreak)?.style.color;
  return {
    style: {
      fillColor,
      lineColor: strokeColor === "none" ? void 0 : strokeColor,
      ...fontColor && { fontColor }
    },
    drawing: {
      fillColor,
      fillNone: shape.fillMode === "none",
      fillOpacity: shape.fillOpacity,
      fillGradientStops: shape.fillGradientStops,
      fillGradientType: shape.fillGradientType,
      fillGradientAngle: shape.fillGradientAngle,
      fillPatternPreset: void 0,
      fillBlipEmbedId: void 0,
      fillImageUrl: void 0,
      pictureFill: void 0,
      strokeColor,
      strokeWidth: shape.strokeWidth === void 0 ? void 0 : shape.strokeWidth * 0.75,
      ...fontColor && { fontColor, textSegments: patch.textSegments }
    }
  };
}

// src/pptx/web-components/contextual-smartart-ribbon.ts
function renderSmartArtControls(ctx, fields, element) {
  const { text, patch, command, number, toggle, color } = fields;
  const data = element.smartArtData;
  const nodes = ctx.nodeIds.flatMap((id) => data?.nodes.find((item) => item.id === id) ?? []);
  const shapes = data?.drawingShapes ?? [];
  const targetShapes = nodes.map(
    (node2) => shapes[findDiagramShapeIndex(shapes, data?.nodes ?? [], node2.id)]
  );
  const node = nodes[0];
  const shape = targetShapes[0];
  const nodeRequired = nodes.length ? void 0 : text("pptx.mediaRibbon.node", "Select a SmartArt node on the slide.");
  const shapeRequired = nodes.length && targetShapes.every(Boolean) ? void 0 : text(
    "pptx.mediaRibbon.nodeGeometryUnavailable",
    "The selected node has no editable drawing shape."
  );
  const updateShape = (update) => {
    if (!data || shapeRequired) return;
    let drawingShapes = data.drawingShapes;
    for (const { id } of nodes)
      drawingShapes = patchDiagramShape(drawingShapes, data.nodes, id, update);
    patch({ smartArtData: { ...data, drawingShapes, drawingDirty: true } });
  };
  const style = (stylePatch) => {
    if (!data || !nodes.length) return;
    const next = nodes.reduce(
      (previous, { id }) => setDiagramNodeStyle(previous, id, stylePatch),
      data
    );
    patch({ smartArtData: next });
  };
  const gallery = (control, descriptor, mode, pick) => {
    const reason = nodeRequired ?? shapeRequired;
    return html`<pptx-ui-ribbon-gallery
			data-ribbon-control=${`${ctx.group}.${control}`}
			mode=${mode}
			.descriptor=${{ ...descriptor, disabled: descriptor.disabled || Boolean(reason), disabledReason: reason }}
			.translateLabel=${ctx.state.translate}
			.disabled=${!fields.available}
			@gallery-pick=${({ detail }) => {
      if (fields.available && !reason) pick(detail.itemId);
    }}
		></pptx-ui-ribbon-gallery>`;
  };
  const styleGallery = (id) => gallery(
    "gallery",
    buildRibbonGallery(id, smartArtStyleContext(node, shape, data?.pictureScheme)),
    "inline",
    (itemId) => {
      if (!data || shapeRequired) return;
      let next = data;
      for (const [index, node2] of nodes.entries()) {
        const result = smartArtStylePick(
          id,
          itemId,
          smartArtStyleContext(node2, targetShapes[index], data.pictureScheme)
        );
        if (!result) continue;
        next = setDiagramNodeStyle(next, node2.id, result.style);
        next = {
          ...next,
          drawingShapes: patchDiagramShape(next.drawingShapes, next.nodes, node2.id, (item) => ({
            ...item,
            ...result.drawing
          }))
        };
      }
      if (next !== data) patch({ smartArtData: next });
    }
  );
  switch (ctx.group) {
    case "smartArtFormat.shapes": {
      const resize = (scale) => updateShape((item) => {
        const width = Math.max(1, Math.min(9600, item.width * scale));
        const height = Math.max(1, Math.min(9600, item.height * scale));
        return {
          ...item,
          width,
          height,
          x: item.x + (item.width - width) / 2,
          y: item.y + (item.height - height) / 2
        };
      });
      return html`${gallery(
        "shape",
        smartArtShapeGallery(shape ? shape.shapeType ?? "rect" : void 0),
        "dropdown",
        (shapeType) => {
          const item = shapeGalleryItem(shapeType);
          if (item?.action.kind !== "shape" && item?.action.kind !== "actionButton") return;
          updateShape((current) => ({
            ...current,
            shapeType,
            shapeAdjustments: void 0,
            customGeometryRawData: void 0,
            customGeometryPaths: void 0,
            pathData: void 0
          }));
        }
      )}
			${command("larger", text("pptx.mediaRibbon.larger", "Larger"), () => resize(1.15), shapeRequired)}
			${command("smaller", text("pptx.mediaRibbon.smaller", "Smaller"), () => resize(1 / 1.15), shapeRequired)}`;
    }
    case "smartArtFormat.shapeStyles":
      return html`${styleGallery("shapeStyles")}
			${color("fill", text("pptx.drawing.shapeFill", "Shape Fill"), node?.style?.fillColor ?? shape?.fillColor ?? "#4472c4", (fillColor) => style({ fillColor }), nodeRequired)}
			${color("border", text("pptx.drawing.shapeOutline", "Shape Outline"), node?.style?.lineColor ?? shape?.strokeColor ?? "#000000", (lineColor) => style({ lineColor }), nodeRequired)}`;
    case "smartArtFormat.wordArtStyles":
      return html`${styleGallery("wordArtStyles")}
			${color("color", text("pptx.text.fontColor", "Font Color"), node?.style?.fontColor ?? shape?.fontColor ?? "#000000", (fontColor) => style({ fontColor }), nodeRequired)}
			${toggle("bold", text("pptx.ribbon.bold", "Bold"), nodes.length > 0 && nodes.every((node2) => node2.style?.bold === true), (bold) => style({ bold }), nodeRequired)}
			${toggle("italic", text("pptx.ribbon.italic", "Italic"), nodes.length > 0 && nodes.every((node2) => node2.style?.italic === true), (italic) => style({ italic }), nodeRequired)}`;
    case "smartArtFormat.size":
      return html`${number("width", text("pptx.arrange.width", "Width"), shape?.width ?? 0, 1, 9600, "any", (width) => updateShape((item) => ({ ...item, width })), shapeRequired)}
			${number("height", text("pptx.arrange.height", "Height"), shape?.height ?? 0, 1, 9600, "any", (height) => updateShape((item) => ({ ...item, height })), shapeRequired)}`;
    default:
      return nothing;
  }
}
function renderSmartArtDesignControls(ctx, fields, element) {
  const context = { element, selectedSmartArtNodeId: ctx.nodeIds.at(-1) ?? null };
  return SMARTART_NODE_COMMANDS.map(([control, gallery]) => {
    const descriptor = buildRibbonGallery(gallery, context);
    return html`<pptx-ui-ribbon-gallery
			data-ribbon-control=${`${ctx.group}.${control}`}
			mode="dropdown"
			.descriptor=${descriptor}
			.translateLabel=${ctx.state.translate}
			.disabled=${!fields.available}
			@gallery-pick=${() => {
      const result = applyRibbonGalleryItem(gallery, "run", context);
      if (result?.kind === "element") fields.patch(result.patch);
    }}
		></pptx-ui-ribbon-gallery>`;
  });
}
function ribbonFields(context) {
  const { group, state } = context;
  const element = state.element;
  const available = Boolean(state.editable && element && canInteractWithElement(element, "select"));
  const text = (key, fallback) => insertDialogText(state.translate, key, fallback);
  const unavailable = text("pptx.mediaRibbon.unavailable", "Select an editable object.");
  const patch = (value) => {
    if (available && element) state.patch(element.id, value);
  };
  const id = (name) => `${group}.${name}`;
  const description = (reason) => reason ?? (available ? nothing : unavailable);
  const command = (name, label, run, reason, icon) => html`<pptx-ui-ribbon-command
			data-ribbon-control=${id(name)}
			icon=${icon ?? nothing}
			?icon-only=${Boolean(icon)}
			label=${label}
			title=${reason ?? (available ? label : unavailable)}
			aria-description=${description(reason)}
			?disabled=${!available || Boolean(reason)}
			compact
			@command-request=${() => {
    if (available && !reason) run();
  }}
		></pptx-ui-ribbon-command>`;
  const number = (name, label, value, min, max, step, write, reason) => html`<label
			class="contextual-number"
			data-ribbon-control=${id(name)}
			title=${reason ?? (available ? label : unavailable)}
			aria-description=${description(reason)}
			>${label}
			<input
				aria-label=${label}
				aria-description=${description(reason)}
				type="number"
				min=${min}
				max=${max}
				step=${step}
				.value=${value === void 0 ? "" : String(Number.isFinite(value) ? Number(value.toFixed(3)) : 0)}
				?disabled=${!available || Boolean(reason)}
				@change=${(event) => {
    const input = event.currentTarget;
    if (available && !reason && input.validity.valid && Number.isFinite(input.valueAsNumber))
      write(input.valueAsNumber);
  }}
			/>
		</label>`;
  const toggle = (name, label, value, write, reason) => html`<pptx-ui-ribbon-toggle
			data-ribbon-control=${id(name)}
			label=${label}
			title=${reason ?? (available ? label : unavailable)}
			aria-description=${description(reason)}
			.checked=${value}
			?disabled=${!available || Boolean(reason)}
			@toggle-request=${({ detail }) => {
    if (available && !reason) write(detail.checked);
  }}
		></pptx-ui-ribbon-toggle>`;
  const select = (name, label, value, options, write, reason) => html`<label
			data-ribbon-control=${id(name)}
			title=${reason ?? (available ? label : unavailable)}
			aria-description=${description(reason)}
			>${label}
			<pptx-ui-select
				aria-label=${label}
				aria-description=${description(reason)}
				.value=${value}
				.disabled=${!available || Boolean(reason)}
				@change=${(event) => {
    if (available && !reason) write(event.currentTarget.value);
  }}
			>
				${options.map(([key, option]) => html`<option value=${key}>${option}</option>`)}
			</pptx-ui-select></label
		>`;
  const color = (name, label, value, write, reason) => html`<label
			class="contextual-color"
			data-ribbon-control=${id(name)}
			title=${reason ?? (available ? label : unavailable)}
			aria-description=${description(reason)}
			><input
				type="color"
				aria-label=${label}
				aria-description=${description(reason)}
				.value=${/^#[0-9a-f]{6}$/iu.test(value) ? value : "#000000"}
				?disabled=${!available || Boolean(reason)}
				@change=${(event) => {
    if (available && !reason) write(event.currentTarget.value);
  }}
			/>${label}
		</label>`;
  return { text, unavailable, patch, command, number, toggle, select, color, available };
}

// src/pptx/web-components/contextual-ribbon-controls.ts
function renderContextualControls(context) {
  const element = context.state.element;
  const fields = ribbonFields(context);
  if (context.group.startsWith("chartDesign.") && element?.type === "chart") {
    return renderChartDesignControls(context, fields, element);
  }
  if (context.group === "shapeFormat.arrange" && element) {
    const { text, command, patch, unavailable } = fields;
    const reason = canInteractWithElement(element, "rotate") ? void 0 : unavailable;
    const selectionPane = context.state.selectionPane;
    return html`<div class="contextual-fields">
			${command("rotateRight", text("pptx.pictureFormat.rotateRight", "Rotate Right 90\xB0"), () => patch(quarterTurnPatch(element, true)), reason, "rotate-right")}
			${command("rotateLeft", text("pptx.pictureFormat.rotateLeft", "Rotate Left 90\xB0"), () => patch(quarterTurnPatch(element, false)), reason, "rotate-left")}
			${selectionPane ? command("selectionPane", text("pptx.selectionPane.title", "Selection Pane"), selectionPane, void 0, "list") : nothing}
		</div>`;
  }
  if (context.group === "shapeFormat.size" && element) {
    return html`<div class="contextual-fields"
			>${renderShapeSizeControls(context, fields, element)}</div
		>`;
  }
  if (context.group === "shapeFormat.accessibility" && element) {
    const { altText, selectedIds } = context.state;
    const { command, text, unavailable } = fields;
    const singleSelection = !selectedIds?.length || selectedIds.length === 1 && selectedIds[0] === element.id;
    const reason = altText && singleSelection && shouldShowAccessibilitySection(element) ? void 0 : unavailable;
    return html`<div class="contextual-fields">
			${command("altText", text("pptx.formatPane.altText", "Alt Text"), () => altText?.("altText"), reason)}
		</div>`;
  }
  const controls = element?.type === "media" ? renderMediaControls(context, fields, element) : element?.type === "smartArt" ? context.group === "smartArtDesign.createGraphic" ? renderSmartArtDesignControls(context, fields, element) : renderSmartArtControls(context, fields, element) : nothing;
  return html`<div class="contextual-fields">${controls}</div>`;
}

export { renderContextualControls };
