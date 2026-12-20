import { editableTargets, refusalReason, locatePicture, sourceAttrs, canReplaceImage } from './chunk-AGA6RDYI.js';
import { selectedPicturePos, isPictureNode, pictureOf } from './chunk-2AZB2GWX.js';
import './chunk-QGWYIPRI.js';
import { createDialogShell, dialogActions, onDialogDismiss, localizeDialog, setDialogOpen, isDialogOpen } from './chunk-3KBFP3ZH.js';
import { checkbox, fieldset, dialogButton } from './chunk-YWXTCBDD.js';
import './chunk-Z7YCQDRB.js';
import './chunk-H5AT22L4.js';
import './chunk-XDXV6CB6.js';
import './chunk-IQYJ42MR.js';
import './chunk-H3QEETLK.js';
import './chunk-TZ2VVY2T.js';
import './chunk-SYGHA7SR.js';
import './chunk-2TCULM42.js';
import './chunk-CKDVQ2AH.js';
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
import { wordYjsPluginKey, trackChangesPluginKey } from 'ooxml-core/docx/ui';
import { pictureTargetPixels, compressPictureBytes } from 'ooxml-core/opc/compress-pictures';
import { closeHistory } from 'prosemirror-history';
import { NodeSelection } from 'prosemirror-state';

// src/docx/canvas-raster-codec.ts
var canvasOf = (width, height) => {
  let canvas = document.createElement("canvas");
  return canvas.width = width, canvas.height = height, canvas;
};
function canvasRasterCodec() {
  if (!(typeof createImageBitmap != "function" || typeof document > "u")) {
    try {
      if (!canvasOf(1, 1).getContext("2d")) return;
    } catch {
      return;
    }
    return {
      async decode(bytes, mimeType) {
        let bitmap = await createImageBitmap(new Blob([bytes.slice()], { type: mimeType }), {
          imageOrientation: "none",
          colorSpaceConversion: "none"
        });
        try {
          let context = canvasOf(bitmap.width, bitmap.height).getContext("2d");
          context.drawImage(bitmap, 0, 0);
          let { data } = context.getImageData(0, 0, bitmap.width, bitmap.height), pixels = bitmap.width * bitmap.height, rgb = new Uint8Array(pixels * 3), alpha = new Uint8Array(pixels), transparent = !1;
          for (let i = 0; i < pixels; i++) {
            rgb[i * 3] = data[i * 4], rgb[i * 3 + 1] = data[i * 4 + 1], rgb[i * 3 + 2] = data[i * 4 + 2];
            let a = data[i * 4 + 3];
            alpha[i] = a, a < 255 && (transparent = !0);
          }
          return {
            width: bitmap.width,
            height: bitmap.height,
            rgb,
            ...transparent ? { alpha } : {}
          };
        } finally {
          bitmap.close();
        }
      },
      async encode(raster, format, quality) {
        let canvas = canvasOf(raster.width, raster.height), context = canvas.getContext("2d"), image = context.createImageData(raster.width, raster.height);
        for (let i = 0; i < raster.width * raster.height; i++)
          image.data[i * 4] = raster.rgb[i * 3], image.data[i * 4 + 1] = raster.rgb[i * 3 + 1], image.data[i * 4 + 2] = raster.rgb[i * 3 + 2], image.data[i * 4 + 3] = raster.alpha ? raster.alpha[i] : 255;
        context.putImageData(image, 0, 0);
        let blob = await new Promise(
          (resolve) => canvas.toBlob(resolve, format, quality)
        );
        if (!(!blob || blob.type !== format))
          return new Uint8Array(await blob.arrayBuffer());
      }
    };
  }
}
var DEFAULT_COMPRESS_PPI = 220, MAX_IMAGES = 200, MAX_OUTPUT_BYTES = 64 * 1024 * 1024, PX_PER_INCH = 96, crop = (node) => {
  let edges = pictureOf(node).pictureFill?.crop ?? {};
  return [edges.cropLeft ?? 0, edges.cropTop ?? 0, edges.cropRight ?? 0, edges.cropBottom ?? 0];
}, hasCrop = (edges) => edges.some((edge) => edge !== 0), sameCrop = (a, b) => a.every((edge, i) => edge === b[i]);
function isPlainStretch(node) {
  let layout = pictureOf(node).pictureFill?.layout;
  if (!layout) return true;
  let insets = layout.fillRect ? Object.values(layout.fillRect) : [];
  return !layout.tile && insets.every((inset) => !inset);
}
function isCompressible(node) {
  let type = String(node.attrs.contentType).toLowerCase();
  return canReplaceImage(node) && !node.attrs.svgPartName && (type === "image/png" || type === "image/jpeg") && isPlainStretch(node);
}
function pictureTargets(view, onlyThisPicture) {
  if (onlyThisPicture) {
    let pos = selectedPicturePos(view.state), node = pos === void 0 ? void 0 : view.state.doc.nodeAt(pos);
    return node ? [{ node, pos }] : [];
  }
  let found = [];
  return view.state.doc.descendants((node, pos) => (isPictureNode(node) && found.push({ node, pos }), node.type.name !== "image")), found;
}
function planCompression(view, targets) {
  let suitable = targets.filter(({ node }) => isCompressible(node)), compress = editableTargets(view.state, suitable);
  return {
    compress,
    unsuitable: targets.length - suitable.length,
    refused: suitable.length - compress.length
  };
}
var yieldToBrowser = () => new Promise((resolve) => setTimeout(resolve));
async function compressPictures(host, view, targets, choice, signal) {
  let { doc } = view.state, plan = planCompression(view, targets), report = {
    compressed: 0,
    skipped: plan.unsuitable + plan.refused,
    refused: plan.refused,
    bytesSaved: 0
  }, groups = /* @__PURE__ */ new Map();
  for (let target of plan.compress) {
    let partName = String(target.node.attrs.partName);
    groups.set(partName, [...groups.get(partName) ?? [], target]);
  }
  let rewritten = [], outputBytes = 0, codec = host.codec?.();
  for (let [partName, group] of groups) {
    let bytes = host.media(partName);
    if (!bytes || rewritten.length >= MAX_IMAGES || outputBytes >= MAX_OUTPUT_BYTES) {
      report.skipped += group.length;
      continue;
    }
    if (await yieldToBrowser(), signal?.aborted) return { ...report, aborted: true };
    let outcome = await compressGroup(bytes, group, choice, codec);
    if (!outcome) {
      report.skipped += group.length;
      continue;
    }
    outputBytes += outcome.part.bytes.length, rewritten.push({ ...outcome, targets: group, before: bytes.length });
  }
  if (host.view() !== view || view.isDestroyed || !view.editable || signal?.aborted)
    return { ...report, aborted: true };
  let tr = view.state.tr, added = /* @__PURE__ */ new Map();
  for (let result of rewritten) {
    let present = result.targets.flatMap((target) => {
      let pos = locatePicture(target, doc, view.state.doc);
      return pos === void 0 ? [] : [{ node: target.node, pos }];
    }), allowed = editableTargets(view.state, present);
    if (report.refused += present.length - allowed.length, report.skipped += result.targets.length - allowed.length, !allowed.length) continue;
    let name;
    try {
      name = host.newMediaPartName(result.part.contentType), host.stageMedia(name, result.part);
    } catch (cause) {
      report.error ??= cause instanceof Error ? cause : new Error(String(cause)), report.skipped += allowed.length;
      continue;
    }
    host.pendingMedia.set(name, result.part), added.set(name, { ...result, targets: allowed });
    for (let { node, pos } of allowed) {
      let { crop: _crop, ...fill2 } = pictureOf(node).pictureFill ?? { kind: "picture" };
      tr.setNodeMarkup(pos, void 0, {
        ...node.attrs,
        ...sourceAttrs(node),
        partName: name,
        contentType: result.part.contentType,
        pictureFill: JSON.stringify(result.deletedCrop ? fill2 : pictureOf(node).pictureFill)
      });
    }
  }
  if (!added.size) return report;
  let history = wordYjsPluginKey.getState(view.state);
  history?.stopCapturing(), tr.setMeta(trackChangesPluginKey, { tracked: true });
  let { selection } = view.state;
  return selection instanceof NodeSelection && tr.setSelection(NodeSelection.create(tr.doc, selection.from)), view.dispatch(closeHistory(tr)), history?.stopCapturing(), host.refresh?.(), countApplied(view.state.doc, added, report), report;
}
function countApplied(doc, added, report) {
  let shown = /* @__PURE__ */ new Map();
  doc.descendants((node) => {
    let { partName } = node.attrs;
    partName && shown.set(partName, (shown.get(partName) ?? 0) + 1);
  });
  for (let [name, { targets, part, before }] of added) {
    let applied = Math.min(targets.length, shown.get(name) ?? 0);
    report.compressed += applied, report.skipped += targets.length - applied, report.refused += targets.length - applied, applied && !shown.has(String(targets[0].node.attrs.partName)) && (report.bytesSaved += Math.max(0, before - part.bytes.length));
  }
}
async function compressGroup(bytes, group, choice, codec) {
  let edges = group.map(({ node }) => crop(node)), deleting = choice.deleteCroppedAreas && hasCrop(edges[0]) && edges.every((each) => sameCrop(each, edges[0])), maxWidthPx = 0, maxHeightPx = 0;
  for (let [index, { node }] of group.entries()) {
    let target = pictureTargetPixels(
      {
        widthInches: Number(node.attrs.widthPx) / PX_PER_INCH,
        heightInches: Number(node.attrs.heightPx) / PX_PER_INCH
      },
      hasCrop(edges[index]) ? edges[index] : void 0,
      choice.ppi,
      deleting
    );
    maxWidthPx = Math.max(maxWidthPx, target.maxWidthPx), maxHeightPx = Math.max(maxHeightPx, target.maxHeightPx);
  }
  try {
    let outcome = await compressPictureBytes(bytes, String(group[0].node.attrs.contentType), {
      target: { maxWidthPx, maxHeightPx },
      ...deleting ? { crop: edges[0], deleteCrop: !0 } : {},
      targetPpi: choice.ppi,
      keepFormat: !0,
      ...codec ? { codec } : {}
    });
    return outcome.status === "skipped" ? void 0 : {
      part: { bytes: outcome.bytes, contentType: outcome.mimeType },
      deletedCrop: outcome.deletedCrop
    };
  } catch {
    return;
  }
}

// src/docx/picture-compress-dialog.ts
var en = {
  title: "Compress Pictures",
  onlyThis: "Apply only to this picture",
  deleteCrop: "Delete cropped areas of pictures",
  resolution: "Resolution",
  hd: "HD (330 ppi)",
  print: "Print (220 ppi)",
  web: "Web (150 ppi)",
  email: "E-mail (96 ppi)",
  plan: "Pictures that will be compressed: {n}. Left as they are (SVG, EMF, WMF and GIF): {m}.",
  none: "There is no picture to compress.",
  working: "Compressing\u2026",
  done: "Pictures compressed: {n}. Skipped: {m}. Saved: {size}.",
  changed: "The document changed while the pictures were compressed, so nothing was changed.",
  refused: "Pictures that cannot be edited: {n}."
}, from = (values) => Object.fromEntries(Object.keys(en).map((key, index) => [key, values[index]])), strings = {
  en,
  fr: from([
    "Compresser les images",
    "Appliquer uniquement \xE0 cette image",
    "Supprimer les zones rogn\xE9es des images",
    "R\xE9solution",
    "HD (330 ppp)",
    "Impression (220 ppp)",
    "Web (150 ppp)",
    "Courrier \xE9lectronique (96 ppp)",
    "Images \xE0 compresser : {n}. Laiss\xE9es telles quelles (SVG, EMF, WMF et GIF) : {m}.",
    "Il n\u2019y a aucune image \xE0 compresser.",
    "Compression en cours\u2026",
    "Images compress\xE9es : {n}. Ignor\xE9es : {m}. \xC9conomis\xE9 : {size}.",
    "Le document a chang\xE9 pendant la compression, rien n\u2019a \xE9t\xE9 modifi\xE9.",
    "Images non modifiables : {n}."
  ]),
  de: from([
    "Bilder komprimieren",
    "Nur auf dieses Bild anwenden",
    "Zugeschnittene Bildbereiche l\xF6schen",
    "Aufl\xF6sung",
    "HD (330 ppi)",
    "Drucken (220 ppi)",
    "Web (150 ppi)",
    "E-Mail (96 ppi)",
    "Zu komprimierende Bilder: {n}. Unver\xE4ndert (SVG, EMF, WMF und GIF): {m}.",
    "Es gibt kein Bild zum Komprimieren.",
    "Wird komprimiert\u2026",
    "Komprimierte Bilder: {n}. \xDCbersprungen: {m}. Eingespart: {size}.",
    "Das Dokument hat sich w\xE4hrend der Komprimierung ge\xE4ndert, daher wurde nichts ge\xE4ndert.",
    "Nicht bearbeitbare Bilder: {n}."
  ]),
  es: from([
    "Comprimir im\xE1genes",
    "Aplicar solo a esta imagen",
    "Eliminar las \xE1reas recortadas de las im\xE1genes",
    "Resoluci\xF3n",
    "HD (330 ppp)",
    "Impresi\xF3n (220 ppp)",
    "Web (150 ppp)",
    "Correo electr\xF3nico (96 ppp)",
    "Im\xE1genes que se comprimir\xE1n: {n}. Sin cambios (SVG, EMF, WMF y GIF): {m}.",
    "No hay ninguna imagen que comprimir.",
    "Comprimiendo\u2026",
    "Im\xE1genes comprimidas: {n}. Omitidas: {m}. Ahorrado: {size}.",
    "El documento cambi\xF3 durante la compresi\xF3n, por lo que no se modific\xF3 nada.",
    "Im\xE1genes que no se pueden editar: {n}."
  ]),
  "zh-CN": from([
    "\u538B\u7F29\u56FE\u7247",
    "\u4EC5\u5E94\u7528\u4E8E\u6B64\u56FE\u7247",
    "\u5220\u9664\u56FE\u7247\u7684\u88C1\u526A\u533A\u57DF",
    "\u5206\u8FA8\u7387",
    "\u9AD8\u6E05 (330 ppi)",
    "\u6253\u5370 (220 ppi)",
    "\u7F51\u9875 (150 ppi)",
    "\u7535\u5B50\u90AE\u4EF6 (96 ppi)",
    "\u5C06\u538B\u7F29\u7684\u56FE\u7247\uFF1A{n}\u3002\u4FDD\u6301\u539F\u6837\uFF08SVG\u3001EMF\u3001WMF \u548C GIF\uFF09\uFF1A{m}\u3002",
    "\u6CA1\u6709\u53EF\u538B\u7F29\u7684\u56FE\u7247\u3002",
    "\u6B63\u5728\u538B\u7F29\u2026",
    "\u5DF2\u538B\u7F29\u7684\u56FE\u7247\uFF1A{n}\u3002\u5DF2\u8DF3\u8FC7\uFF1A{m}\u3002\u8282\u7701\uFF1A{size}\u3002",
    "\u538B\u7F29\u671F\u95F4\u6587\u6863\u5DF2\u66F4\u6539\uFF0C\u56E0\u6B64\u672A\u505A\u4EFB\u4F55\u66F4\u6539\u3002",
    "\u65E0\u6CD5\u7F16\u8F91\u7684\u56FE\u7247\uFF1A{n}\u3002"
  ])
}, PRESETS = [
  [330, "hd"],
  [220, "print"],
  [150, "web"],
  [96, "email"]
], fill = (text, values) => text.replace(/\{(\w+)\}/g, (_, name) => String(values[name] ?? ""));
function createPictureCompressDialog(host) {
  let element = createDialogShell(en.title, "dve-format-dialog dve-picture-compress-dialog"), only = checkbox(en.onlyThis), crop2 = checkbox(en.deleteCrop), radios = PRESETS.map(([ppi, key]) => {
    let wrapper = document.createElement("label");
    wrapper.className = "dve-dialog-check";
    let input = document.createElement("input");
    input.type = "radio", input.name = "dve-compress-ppi", input.value = String(ppi);
    let text = document.createElement("span");
    return wrapper.append(input, text), { ppi, key, input, text, wrapper };
  }), legend = fieldset(en.resolution, ...radios.map(({ wrapper }) => wrapper)), status = document.createElement("p");
  status.className = "dve-dialog-note", status.setAttribute("role", "status");
  let cancel = dialogButton("Cancel"), ok = dialogButton("OK", true), content = [only.wrapper, crop2.wrapper, legend, status, dialogActions(cancel, ok)], running, finished = false, t = () => strings[host.locale()], label = () => {
    let text = t();
    element.heading = text.title, only.input.setAttribute("aria-label", text.onlyThis), only.wrapper.lastElementChild.textContent = text.onlyThis, crop2.input.setAttribute("aria-label", text.deleteCrop), crop2.wrapper.lastElementChild.textContent = text.deleteCrop, legend.firstElementChild.textContent = text.resolution;
    for (let { key, input, text: span } of radios)
      span.textContent = text[key], input.setAttribute("aria-label", text[key]);
  }, refusal = (count) => count ? ` ${fill(t().refused, { n: count })} ${refusalReason(host.protection(), host.locale())}` : "", plan = () => {
    let view = host.view(), targets = view ? pictureTargets(view, only.input.checked) : [], { compress, unsuitable, refused } = view ? planCompression(view, targets) : { compress: [], unsuitable: 0, refused: 0 };
    status.textContent = targets.length ? fill(t().plan, { n: compress.length, m: unsuitable }) + refusal(refused) : t().none, ok.disabled = !compress.length;
  }, hide = () => {
    finished = false, running?.abort(), running = void 0, setDialogOpen(element, false), element.replaceChildren(), host.restoreFocus();
  }, submit = async () => {
    if (finished) return hide();
    let view = host.view();
    if (!view || !host.canEdit() || running) return;
    let controller = running = new AbortController(), choice = {
      ppi: Number(radios.find(({ input }) => input.checked)?.input.value ?? DEFAULT_COMPRESS_PPI),
      onlyThisPicture: only.input.checked,
      deleteCroppedAreas: crop2.input.checked
    }, targets = pictureTargets(view, choice.onlyThisPicture);
    ok.disabled = true, status.textContent = t().working, only.input.disabled = crop2.input.disabled = true;
    for (let { input } of radios) input.disabled = true;
    let report;
    try {
      report = await compressPictures(
        { ...host, codec: canvasRasterCodec },
        view,
        targets,
        choice,
        controller.signal
      );
    } catch (cause) {
      report = { compressed: 0, skipped: targets.length, refused: 0, bytesSaved: 0 }, report.error = cause instanceof Error ? cause : new Error(String(cause));
    }
    if (running !== controller) return;
    if (running = void 0, report.aborted) {
      status.textContent = t().changed, ok.disabled = false;
      return;
    }
    let kb = new Intl.NumberFormat(host.locale(), { maximumFractionDigits: 1 }), size = report.bytesSaved >= 1048576 ? `${kb.format(report.bytesSaved / 1048576)} MB` : `${kb.format(report.bytesSaved / 1024)} KB`;
    status.textContent = fill(t().done, { n: report.compressed, m: report.skipped, size }) + refusal(report.refused) + (report.error ? ` ${report.error.message}` : ""), finished = true, ok.disabled = false;
  };
  return cancel.addEventListener("click", hide), ok.addEventListener("click", () => {
    submit();
  }), only.input.addEventListener("change", plan), onDialogDismiss(element, hide), {
    element,
    close: hide,
    setLocale() {
    },
    get isOpen() {
      return isDialogOpen(element);
    },
    open() {
      if (host.canEdit()) {
        element.replaceChildren(...content), label(), localizeDialog(element, host.locale()), element.heading = t().title, only.input.disabled = crop2.input.disabled = false;
        for (let { input } of radios) input.disabled = false;
        only.input.checked = true, crop2.input.checked = true;
        for (let { ppi, input } of radios) input.checked = ppi === DEFAULT_COMPRESS_PPI;
        plan(), setDialogOpen(element, true), (ok.disabled ? cancel : ok).focus();
      }
    }
  };
}

export { createPictureCompressDialog };
