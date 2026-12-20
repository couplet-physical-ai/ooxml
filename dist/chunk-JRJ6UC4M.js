import { numberInput, field, textArea, checkbox } from './chunk-WF4LZ3FD.js';
import { showDialog } from './chunk-HTFW6GJW.js';
import { WORD_ART_STYLES, wordArtRgb, PICTURE_STYLES, parseShapeStylePick } from 'ooxml-core/drawingml';
import { shapeColor, anchorToPixelBox, createGridMetrics } from 'ooxml-core/xlsx';

var EFFECT_SLOTS = ["innerShadow", "glow", "softEdge", "reflection"];
function isShapeEffectArg(arg) {
  if (!arg || typeof arg != "object") return false;
  let { effect, preset } = arg;
  return EFFECT_SLOTS.some((slot) => slot === effect) && (preset === null || typeof preset == "string");
}
function bounded(input) {
  let value = input.valueAsNumber;
  return Number.isFinite(value) && input.validity.valid ? value : void 0;
}
async function paint(ctx, label, initial, allowNone) {
  let color = ctx.host.ownerDocument.createElement("input");
  color.type = "color", color.value = "#" + (wordArtRgb(initial?.replace(/^#/, "")) ?? "000000");
  let none = checkbox(ctx, "None", allowNone && !initial);
  return color.disabled = none.input.checked, none.input.addEventListener("change", () => {
    color.disabled = none.input.checked;
  }), showDialog(ctx, {
    name: "drawing-color",
    heading: label,
    body: [field(ctx, "Color", color), ...allowNone ? [none.wrapper] : []],
    submit: () => none.input.checked ? null : color.value.slice(1)
  });
}
var presetIndex = (arg) => typeof arg == "string" && /^\d{1,2}$/.test(arg) ? Number(arg) : -1;
async function runDrawingFormat(ctx, selected, live, apply, id, arg) {
  let {
    current: { ws, sheet, session, workbook },
    drawing,
    index
  } = selected, model = selected.kind === "shape" ? selected.shape : selected.drawing, label = ctx.commands.get(id)?.label ?? "";
  switch (id) {
    case "drawing.alt-text": {
      let input = textArea(ctx, model.description ?? "", 4);
      input.maxLength = 4096, await showDialog(ctx, {
        name: "drawing-alt-text",
        heading: label,
        body: field(ctx, "Description", input),
        submit: () => apply({ kind: "altText", text: input.value }) || void 0
      });
      return;
    }
    case "drawing.size": {
      let box = anchorToPixelBox(ws, drawing.anchor, createGridMetrics(ws, { zoom: 100 })), width = numberInput(ctx, Math.round(box.w), 4, 1e4), height = numberInput(ctx, Math.round(box.h), 4, 1e4);
      await showDialog(ctx, {
        name: "drawing-size",
        heading: label,
        body: [field(ctx, "Width (px)", width), field(ctx, "Height (px)", height)],
        submit: () => {
          let w = bounded(width), h = bounded(height);
          return w !== void 0 && h !== void 0 && apply({ kind: "size", width: w, height: h }) || void 0;
        }
      });
      return;
    }
    case "drawing.shape-style": {
      let pick = typeof arg == "string" ? parseShapeStylePick(arg) : void 0;
      pick && apply({ kind: "shapeStyle", ...pick });
      return;
    }
    case "picture.style": {
      typeof arg == "string" && PICTURE_STYLES.some(({ key }) => key === arg) && apply({ kind: "pictureStyle", style: arg });
      return;
    }
    case "drawing.edit-shape":
      typeof arg == "string" && apply({ kind: "geometry", preset: arg });
      return;
    case "drawing.shape-fill":
    case "drawing.shape-outline":
    case "picture.border": {
      let active = id === "drawing.shape-fill" && selected.kind === "shape" ? selected.shape.fill : model.line?.fill, initial = active?.kind === "solid" ? shapeColor(active.color, workbook.theme) : void 0, color = await paint(ctx, label, initial, true);
      color !== void 0 && apply({ kind: id === "drawing.shape-fill" ? "fill" : "outline", color });
      return;
    }
    case "drawing.shape-effects":
    case "picture.effects":
      typeof arg == "boolean" ? apply({ kind: "shadow", enabled: arg }) : id === "drawing.shape-effects" && isShapeEffectArg(arg) && apply({ kind: "shapeEffect", effect: arg.effect, preset: arg.preset });
      return;
    case "picture.reset":
      apply({ kind: "resetPicture" });
      return;
    case "drawing.word-art-style":
    case "drawing.text-fill":
    case "drawing.text-outline":
    case "drawing.text-effects": {
      if (selected.kind !== "shape" || !selected.shape.wordArt || !selected.shape.text) return;
      let { wordArt: previous, text } = selected.shape, style = { ...previous };
      if (id === "drawing.word-art-style") {
        let preset = WORD_ART_STYLES[presetIndex(arg)];
        if (!preset) return;
        style = { ...preset, ...previous.warp ? { warp: previous.warp } : {} };
      } else if (id === "drawing.text-effects")
        if (arg === true) style.shadow = "404040";
        else if (arg === false) delete style.shadow;
        else return;
      else {
        let isFill = id === "drawing.text-fill", color = await paint(ctx, label, isFill ? previous.fill : previous.outline, !isFill);
        if (color === void 0) return;
        let rgb = wordArtRgb(color);
        isFill && rgb ? (style.fill = rgb, delete style.gradient) : rgb ? style.outline = rgb : delete style.outline;
      }
      live() && session.editWordArt(sheet, index, { text: text.text, style });
      return;
    }
    default:
      if (selected.kind === "picture") {
        let { runPictureAdjustment } = await import('./picture-adjustment-AYUUMZHV.js');
        live() && await runPictureAdjustment(ctx, selected, live, apply, id, arg);
      }
  }
}

export { bounded, runDrawingFormat };
