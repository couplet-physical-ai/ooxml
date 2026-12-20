import { captureScreenshotFile } from './chunk-WFDL47XY.js';
import { canCaptureDisplay } from './chunk-4KOXU7WR.js';
import { pickOfficeIcon } from './chunk-4W2AFXBW.js';
import { showOfficeServiceDialog, officeServiceLink } from './chunk-5BZ4E2YZ.js';
import { getCell, pictureAnchorAt, IMAGE_EXTENSIONS, MAX_SHARED_CELL_PICTURE_BYTES, cellView } from 'ooxml-core/xlsx';
import { INSERT_CHART_TYPES, target, editing, sheetLocked, icon, sharedPictureAccepted } from 'ooxml-core/xlsx/ui';

// src/form/microsoft-forms.ts
var RESPOND_PATH = "/pages/responsepage.aspx";
function microsoftFormsResponseUrl(value) {
  try {
    let url = new URL(value.trim());
    if (url.protocol !== "https:" || url.username || url.password || url.port) return;
    if ((url.hostname === "forms.office.com" || url.hostname === "forms.cloud.microsoft") && (url.pathname.toLowerCase() === RESPOND_PATH && url.searchParams.get("id")?.trim() || /^\/r\/[a-z\d]+\/?$/iu.test(url.pathname)))
      return url.href;
  } catch {
    return;
  }
}
function pickMicrosoftForm(host, t) {
  let doc = host.ownerDocument, dialog = showOfficeServiceDialog(host, t("Forms"), t("Close")), form = doc.createElement("form"), title = doc.createElement("input");
  title.value = t("Open form"), title.maxLength = 120;
  let address = doc.createElement("input");
  address.type = "url", address.required = true;
  let button = doc.createElement("button");
  button.type = "submit", button.textContent = t("Insert link");
  let field = (label, input) => {
    let row = doc.createElement("p"), wrapper = doc.createElement("label");
    return wrapper.append(doc.createTextNode(t(label) + " "), input), row.append(wrapper), row;
  };
  return form.append(
    officeServiceLink(doc, t("Create or manage a form"), "https://forms.office.com/"),
    field("Text to display", title),
    field("Microsoft Forms response link", address),
    button
  ), dialog.append(form), new Promise((resolve) => {
    address.addEventListener("input", () => address.setCustomValidity("")), form.addEventListener("submit", (event) => {
      event.preventDefault();
      let url = microsoftFormsResponseUrl(address.value);
      if (!url) {
        address.setCustomValidity(t("Enter a Microsoft Forms response link.")), address.reportValidity();
        return;
      }
      resolve({ title: title.value.trim() || t("Open form"), url }), dialog.close();
    }), dialog.addEventListener("office-dialog-close", () => resolve(void 0), { once: true }), dialog.show(), address.focus();
  });
}

// src/form/local-svg.ts
async function renderLocalSvg(doc, svg, width, height) {
  let image = doc.createElement("img"), url = URL.createObjectURL(new Blob([svg], { type: "image/svg+xml" }));
  try {
    image.src = url, await image.decode();
    let canvas = doc.createElement("canvas");
    canvas.width = width, canvas.height = height;
    let context = canvas.getContext("2d");
    if (!context) throw new Error("Could not render the graphic.");
    return context.drawImage(image, 0, 0, width, height), canvas;
  } finally {
    URL.revokeObjectURL(url);
  }
}
async function iconPngFile(doc, icon3) {
  let canvas = await renderLocalSvg(doc, icon3.svg, 96, 96), png = await new Promise((resolve) => canvas.toBlob(resolve, "image/png"));
  if (!png) throw new Error("Could not render the icon.");
  return new File([png], `${icon3.name}.png`, { type: png.type });
}
var INVALID_PICTURE = "Use a PNG, JPEG or GIF picture within the size limits.", TOO_LARGE_TO_SHARE = "Pictures in cells are shared up to 4 MB. Choose a smaller picture.";
function refusedWhileShared(ctx, size) {
  return !ctx.isCollaborating?.() || size <= MAX_SHARED_CELL_PICTURE_BYTES ? false : (ctx.toast(ctx.t(TOO_LARGE_TO_SHARE), "warning"), true);
}
async function insertCellPicture(ctx, current, file) {
  if (file.size > 8 * 1024 * 1024) {
    ctx.toast(ctx.t(INVALID_PICTURE), "warning");
    return;
  }
  if (refusedWhileShared(ctx, file.size)) return;
  let bytes = new Uint8Array(await file.arrayBuffer());
  ctx.readOnly() || ctx.session() !== current.session || target(ctx)?.ws !== current.ws || sheetLocked(ctx) || current.session.addCellPicture(current.sheet, current.active, bytes) || ctx.toast(ctx.t(INVALID_PICTURE), "warning");
}
function selectedCellPicture(ctx) {
  let current = target(ctx);
  if (!current || ctx.selection.get().drawing !== void 0) return;
  let { row, col } = current.active, cell = getCell(current.ws, row, col);
  if (!cell || cell.formula !== void 0 || !cell.inCellPicture && cell.valueMetadata === void 0)
    return;
  let picture = cellView(current.session.workbook, current.sheet, row, col).picture;
  return picture ? { current, picture } : void 0;
}
function selectedDrawingPicture(ctx) {
  let current = target(ctx), index = ctx.selection.get().drawing;
  return current && index !== void 0 && current.ws.drawings[index]?.kind === "image" ? { current, index } : void 0;
}
function cellPictureCommands() {
  return [
    editing({
      id: "picture.place-in-cell",
      label: "Convert to In-Cell Picture",
      unavailable: "Select a floating picture on an editable sheet.",
      icon: icon("picture"),
      enabled: (ctx) => !!selectedDrawingPicture(ctx),
      run: (ctx) => {
        let selected = selectedDrawingPicture(ctx);
        if (!selected) return;
        let { current, index } = selected, drawing = current.ws.drawings[index], bytes = drawing?.kind === "image" ? current.session.workbook.source?.parts.get(drawing.partName) : void 0;
        if (refusedWhileShared(ctx, bytes?.length ?? 0)) return;
        let at = current.session.placePictureInCell(current.sheet, index);
        at ? ctx.selection.set({
          active: at,
          anchor: at,
          ranges: [{ start: at, end: at }],
          drawing: void 0
        }) : ctx.toast(ctx.t(INVALID_PICTURE), "warning");
      }
    }),
    editing({
      id: "picture.place-over-cells",
      label: "Convert to Floating Picture",
      unavailable: "Select an in-cell picture on an editable sheet.",
      icon: icon("picture"),
      enabled: (ctx) => !!selectedCellPicture(ctx),
      run: (ctx) => {
        let selected = selectedCellPicture(ctx);
        if (!selected) return;
        let { current } = selected, index = current.session.placePictureOverCells(current.sheet, current.active);
        index !== void 0 && ctx.selection.set({ drawing: index });
      }
    }),
    editing({
      id: "picture.cell-alt-text",
      label: "Alt Text",
      unavailable: "Select an in-cell picture on an editable sheet.",
      enabled: (ctx) => !!selectedCellPicture(ctx),
      run: async (ctx) => {
        let selected = selectedCellPicture(ctx);
        if (!selected) return;
        let { editPictureAltText } = await import('./rich-values-PNB24ACG.js');
        await editPictureAltText(ctx, selected.current, selected.picture.altText);
      }
    })
  ];
}

// src/xlsx/commands/insert.ts
var PICTURE_TYPES = ["image/png", "image/jpeg", "image/gif", "image/bmp", "image/webp"].filter(
  (type) => type in IMAGE_EXTENSIONS
), CHART_GLYPHS = {
  column: "chartColumn",
  line: "chartLine",
  pie: "chartPie",
  bar: "chartBar",
  area: "chartArea",
  scatter: "chartScatter",
  doughnut: "chartPie",
  radar: "chartLine"
}, CHART_TYPES = INSERT_CHART_TYPES.map(([type, label]) => [type, label, CHART_GLYPHS[type] ?? "chartColumn"]);
function pickImage(ctx, accept = PICTURE_TYPES.join(",")) {
  return new Promise((resolve) => {
    let input = ctx.host.ownerDocument.createElement("input");
    input.type = "file", input.accept = accept, input.hidden = true, input.addEventListener("change", () => {
      resolve(input.files?.[0] ?? void 0), input.remove();
    }), input.addEventListener("cancel", () => {
      resolve(void 0), input.remove();
    }), ctx.root.append(input), input.click();
  });
}
async function imageSize(file) {
  try {
    let bitmap = await createImageBitmap(file), size = { width: bitmap.width, height: bitmap.height };
    return bitmap.close(), size;
  } catch {
    return { width: 320, height: 240 };
  }
}
async function insertPicture(ctx, file, t = target(ctx)) {
  if (!t) return;
  if (!PICTURE_TYPES.includes(file.type)) {
    ctx.toast(
      ctx.t("This picture format is not supported. Use PNG, JPEG, GIF, BMP or WebP."),
      "warning"
    );
    return;
  }
  let bytes = new Uint8Array(await file.arrayBuffer()), { width, height } = await imageSize(file), live = target(ctx);
  ctx.readOnly() || live?.session !== t.session || live.ws !== t.ws || (t.session.addImage(
    t.sheet,
    bytes,
    file.type,
    pictureAnchorAt(t.active, width, height),
    file.name
  ), ctx.selection.set({ drawing: t.ws.drawings.length - 1 }), ctx.isCollaborating?.() && !sharedPictureAccepted(bytes, file.type) && ctx.toast(ctx.t(LOCAL_PICTURE), "warning"));
}
var LOCAL_PICTURE = "This picture is only on this device. Collaborators see pictures in PNG, JPEG or GIF up to 4 MB.";
async function wordArtDialog(ctx, edit) {
  let current = target(ctx);
  if (!current) return;
  let index = ctx.selection.get().drawing, drawing = edit && index !== void 0 ? current.ws.drawings[index] : void 0, shape = drawing?.kind === "unsupported" ? drawing.shape : void 0, initial = shape?.wordArt && shape.text ? { text: shape.text.text, style: shape.wordArt } : void 0;
  if (edit && !initial) return;
  let t = (label) => ctx.t(label), { pickWordArt } = await import('./word-art-picker-VNWQQQAR.js');
  if (ctx.session() !== current.session || ctx.activeSheet() !== current.sheet || ctx.readOnly())
    return;
  let value = await pickWordArt(
    ctx.root,
    {
      heading: t(edit ? "Edit WordArt" : "WordArt"),
      text: t("WordArt text"),
      placeholder: t("Your text here"),
      style: (n) => t("WordArt style {n}").replace("{n}", String(n)),
      transform: t("Transform"),
      preview: t("Preview"),
      locale: ctx.locale(),
      confirm: t(edit ? "Apply" : "Insert"),
      cancel: t("Cancel"),
      close: t("Close")
    },
    initial
  ), live = target(ctx);
  if (!value || ctx.readOnly() || current.session !== live?.session || current.ws !== live.ws)
    return;
  if (edit) {
    index !== void 0 && drawing === live.ws.drawings[index] && live.session.editWordArt(live.sheet, index, value);
    return;
  }
  let anchor = pictureAnchorAt(
    current.active,
    Math.min(650, Math.max(190, value.text.length * 23 + 24)),
    value.style.warp ? 115 : 75
  ), added = live.session.addWordArt(live.sheet, anchor, value);
  ctx.selection.set({ drawing: added });
}
function selectedSvg(ctx) {
  let current = target(ctx), index = ctx.selection.get().drawing;
  if (!current || index === void 0) return;
  let drawing = current.ws.drawings[index];
  return drawing?.kind === "image" && drawing.svgPartName ? { current, drawing, index } : void 0;
}
async function graphicsFill(ctx) {
  let selected = selectedSvg(ctx);
  if (!selected) return;
  let { pickGraphicsFill } = await import('./graphics-fill-H5NCM6MJ.js'), t = (label) => ctx.t(label), patch = await pickGraphicsFill(ctx.root, selected.drawing.effects, {
    heading: t("Graphics Fill"),
    color: t("Color"),
    reset: t("No Recolor"),
    cancel: t("Cancel"),
    close: t("Close"),
    apply: t("Apply")
  }), live = selectedSvg(ctx);
  !patch || ctx.readOnly() || live?.current.session !== selected.current.session || live.drawing !== selected.drawing || live.index !== selected.index || live.current.session.editPictureEffects(live.current.sheet, live.index, patch);
}
function insertCommands() {
  return [
    editing({
      id: "insert.forms",
      label: "Forms",
      icon: "forms",
      lock: "insertHyperlinks",
      run: async (ctx) => {
        let current = target(ctx);
        if (!current) return;
        let form = await pickMicrosoftForm(ctx.root, (label) => ctx.t(label)), live = target(ctx);
        if (!form || ctx.readOnly() || sheetLocked(ctx, "insertHyperlinks") || live?.ws !== current.ws || live.session !== current.session)
          return;
        let { row, col } = current.active, range = { start: current.active, end: current.active }, cell = getCell(current.ws, row, col);
        current.session.batch("Insert form link", () => {
          !cell?.formula && (cell?.value == null || cell.value === "") && current.session.setCellValue(current.sheet, row, col, form.title), current.session.setHyperlink(current.sheet, range, {
            target: form.url,
            display: form.title
          });
        });
      }
    }),
    editing({
      id: "insert.table",
      label: "Table",
      icon: icon("table"),
      shortcut: "Ctrl+T",
      lock: false,
      run: (ctx) => {
        ctx.dialogs.open("create-table");
      }
    }),
    editing({
      id: "insert.pictures",
      label: "Place over Cells",
      icon: icon("picture"),
      lock: "objects",
      run: async (ctx) => {
        let file = await pickImage(ctx);
        file && await insertPicture(ctx, file);
      }
    }),
    editing({
      id: "insert.picture-in-cell",
      label: "Place in Cell",
      unavailable: "Select a cell on an editable sheet.",
      icon: icon("picture"),
      run: async (ctx) => {
        let current = target(ctx);
        if (!current) return;
        let file = await pickImage(ctx);
        file && await insertCellPicture(ctx, current, file);
      }
    }),
    ...cellPictureCommands(),
    ...[
      ["screenshot", "Screenshot"],
      ["screen-clipping", "Screen Clipping"]
    ].map(
      ([id, label]) => editing({
        id: "insert." + id,
        label,
        icon: icon("picture"),
        lock: "objects",
        enabled: canCaptureDisplay,
        run: async (ctx) => {
          let current = target(ctx);
          if (!current) return;
          let t = (key) => ctx.t(key), file = await captureScreenshotFile(
            ctx.root,
            t("Screenshot"),
            id === "screen-clipping" ? {
              heading: t("Screen Clipping"),
              close: t("Close"),
              cancel: t("Cancel"),
              insert: t("Insert"),
              x: "X",
              y: "Y",
              width: t("Width"),
              height: t("Height")
            } : void 0
          );
          file && await insertPicture(ctx, file, current);
        }
      })
    ),
    editing({
      id: "insert.icons",
      label: "Icons",
      icon: "insertIcons",
      lock: "objects",
      run: async (ctx) => {
        let before = target(ctx);
        if (!before) return;
        let t = (key) => ctx.t(key);
        try {
          let selected = await pickOfficeIcon(ctx.root, {
            heading: t("Icons"),
            search: t("Search icons"),
            color: t("Icon color"),
            empty: t("No matching icons."),
            cancel: t("Cancel"),
            insert: t("Insert"),
            close: t("Close"),
            iconName: t
          });
          if (!selected.length) return;
          let icons = await Promise.all(
            selected.map(async (icon3) => {
              let file = await iconPngFile(ctx.host.ownerDocument, icon3);
              return {
                name: icon3.name,
                png: new Uint8Array(await file.arrayBuffer()),
                svg: new TextEncoder().encode(icon3.svg)
              };
            })
          ), live = target(ctx);
          if (live?.session !== before.session || live.ws !== before.ws || ctx.readOnly()) return;
          live.session.batch(t("Icons"), () => {
            for (let [index, icon3] of icons.entries()) {
              let anchor = pictureAnchorAt(before.active, 96, 96);
              anchor.from.colOffset += index % 4 * 104 * 9525, anchor.from.rowOffset += Math.floor(index / 4) * 104 * 9525, live.session.addImage(live.sheet, icon3.png, "image/png", anchor, icon3.name, icon3.svg);
            }
          }), ctx.selection.set({ drawing: live.ws.drawings.length - 1 });
        } catch {
          ctx.toast(t("Could not insert the icon."), "error");
        }
      }
    }),
    editing({
      id: "insert.chart",
      label: "Recommended Charts",
      icon: icon("chartRecommended"),
      lock: "objects",
      run: (ctx, arg) => {
        ctx.dialogs.open("insert-chart", { type: typeof arg == "string" ? arg : "column" });
      }
    }),
    editing({
      id: "insert.word-art",
      label: "WordArt",
      icon: "insertWordArt",
      lock: "objects",
      run: (ctx) => wordArtDialog(ctx, false)
    }),
    editing({
      id: "drawing.graphics-fill",
      label: "Graphics Fill",
      icon: icon("fillColor"),
      lock: "objects",
      run: (ctx) => graphicsFill(ctx).catch((error) => ctx.toast(String(error), "error"))
    }),
    editing({
      id: "drawing.edit-word-art",
      label: "Edit WordArt",
      icon: "insertWordArt",
      lock: "objects",
      run: (ctx) => wordArtDialog(ctx, true)
    }),
    ...CHART_TYPES.slice(0, 6).map(
      ([type, label, glyph]) => editing({
        id: `insert.chart-${type}`,
        label: `Insert ${label} Chart`,
        icon: icon(glyph),
        lock: "objects",
        run: (ctx) => {
          ctx.dialogs.open("insert-chart", { type });
        }
      })
    ),
    editing({
      id: "insert.link",
      label: "Link",
      icon: icon("link"),
      shortcut: "Ctrl+K",
      lock: false,
      run: (ctx) => {
        ctx.dialogs.open("hyperlink");
      }
    }),
    editing({
      id: "insert.comment",
      label: "Comment",
      icon: icon("commentNew"),
      lock: false,
      run: (ctx) => {
        ctx.commands.run("review.new-comment");
      }
    }),
    editing({
      id: "insert.symbol",
      label: "Symbol",
      icon: icon("symbol"),
      lock: false,
      run: (ctx) => {
        ctx.dialogs.open("symbol");
      }
    })
  ];
}

export { CHART_TYPES, insertCommands, pickImage, selectedSvg };
