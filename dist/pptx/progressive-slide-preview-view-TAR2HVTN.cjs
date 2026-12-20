'use strict';

var chunkZTKGGMKX_cjs = require('./chunk-ZTKGGMKX.cjs');
require('./chunk-RW3O45XF.cjs');
require('./chunk-YCZ6I3OF.cjs');
require('./chunk-SAW5MK3X.cjs');
var chunkTQCABOK2_cjs = require('./chunk-TQCABOK2.cjs');
require('./chunk-WB5OUFFX.cjs');
require('./chunk-O774OA4W.cjs');
require('./chunk-GSZCPUCF.cjs');
var chunkYKJD2CKV_cjs = require('./chunk-YKJD2CKV.cjs');
require('./chunk-DGZ65XEZ.cjs');
require('./chunk-6LAV7QXT.cjs');
require('./chunk-OUZ46KJO.cjs');
require('./chunk-NNFAQU2C.cjs');
require('./chunk-EAZ7FO4E.cjs');
require('./chunk-JKIRL6YJ.cjs');
require('./chunk-GLPYTOQG.cjs');
require('./chunk-2UF7LPUU.cjs');
require('./chunk-IFTSGHU2.cjs');
require('./chunk-RAJSISPT.cjs');
require('./chunk-VF3VZ76J.cjs');
require('./chunk-AG5KC57I.cjs');
require('./chunk-H2E3V352.cjs');
require('./chunk-ZNJIQQX4.cjs');
require('./chunk-2IHRYW64.cjs');
require('./chunk-AKYE7XND.cjs');
require('./chunk-X2UAJEJJ.cjs');
require('./chunk-J6YMDSLU.cjs');
require('./chunk-VPL3FOZA.cjs');
require('./chunk-OCRITRAE.cjs');
require('./chunk-52LKIMK3.cjs');
require('./chunk-EUPLKPTJ.cjs');
require('./chunk-UGSHCUGS.cjs');
require('./chunk-PUUOGGFU.cjs');
require('./chunk-JRDBDVHA.cjs');
require('./chunk-ANJCNHMY.cjs');
require('./chunk-WICUYWD3.cjs');
require('./chunk-QEUPLALE.cjs');
require('./chunk-FMUIMOOR.cjs');
require('./chunk-AATKGZ5D.cjs');
require('./chunk-HYGD5VKD.cjs');
require('./chunk-RJOR6XNG.cjs');
require('./chunk-RC3VAESC.cjs');
require('./chunk-XENKDXY6.cjs');
require('./chunk-BI5RL2PV.cjs');
require('./chunk-T7ZAVLEE.cjs');
require('./chunk-YKQC6SDC.cjs');
require('./chunk-W3X2UVYQ.cjs');
require('./chunk-IRNHCNLL.cjs');
require('./chunk-YLDAB7ZK.cjs');
require('./chunk-IOR4KOGN.cjs');
require('./chunk-X7FS7XHU.cjs');
require('./chunk-JX53WK77.cjs');
require('./chunk-6LJ6INEY.cjs');
require('./chunk-NTXHQHCS.cjs');
require('./chunk-JJP5HOLA.cjs');
require('./chunk-D6R2IIWS.cjs');
require('./chunk-OS7OGEUG.cjs');
var chunk76RHZUC6_cjs = require('./chunk-76RHZUC6.cjs');
require('./chunk-P27CIE4O.cjs');
require('./chunk-RVSFPUF4.cjs');
require('./chunk-REBRQWZA.cjs');
require('./chunk-HTLGCYNA.cjs');
require('./chunk-QAK4BGPO.cjs');
require('./chunk-POUQZENC.cjs');
require('./chunk-WB25PCHQ.cjs');
require('./chunk-CDTKROEH.cjs');
require('./chunk-ZJFN5POF.cjs');
require('./chunk-FQUX6AUU.cjs');
require('./chunk-ILK3L4ZV.cjs');
require('./chunk-USBRSEJK.cjs');
require('./chunk-LPX27W27.cjs');
require('./chunk-JKGLWPHS.cjs');
require('./chunk-JUW2EXXO.cjs');
require('./chunk-23WEOWLT.cjs');
require('./chunk-BREQNIQL.cjs');
require('./chunk-KCPJIUXR.cjs');
require('./chunk-G4WRLFMJ.cjs');
require('./chunk-TZF262D7.cjs');
require('./chunk-FI2ATACZ.cjs');
require('./chunk-HJ3JZXOL.cjs');
require('./chunk-73IDQGYI.cjs');
require('./chunk-3CYWRMYZ.cjs');
require('./chunk-EW5DW5KR.cjs');
require('./chunk-FGKPZFLL.cjs');
require('./chunk-UPN5FFKP.cjs');
require('./chunk-PC43NNDU.cjs');
require('./chunk-FSWLN7FH.cjs');
require('./chunk-YEHR47HA.cjs');
require('./chunk-3NTAMS6R.cjs');
require('./chunk-3CBZLIWH.cjs');
require('./chunk-AFXMQIIY.cjs');
require('./chunk-25XJVNO6.cjs');
require('./chunk-T4QQARNZ.cjs');
require('./chunk-APU4MA52.cjs');
require('./chunk-3RIGT7H6.cjs');
require('./chunk-PBZWDEXQ.cjs');

// src/pptx/loader/progressive-slide-preview-view.ts
function makePreview(host, t, progress) {
  const doc = host.ownerDocument;
  const view = doc.defaultView;
  const root = doc.createElement("div");
  const canvas = doc.createElement("div");
  const rail = doc.createElement("div");
  const registry = chunkZTKGGMKX_cjs.createLazyChartRegistry();
  const size = { width: progress.width, height: progress.height };
  const drawn = /* @__PURE__ */ new Map();
  let frame;
  const unwatchFonts = chunk76RHZUC6_cjs.onFontSetChange(doc.fonts, () => {
    if (frame !== void 0 || !view) return;
    frame = view.requestAnimationFrame(() => {
      frame = void 0;
      for (const redraw of drawn.values()) redraw();
    });
  });
  const unwatchCharts = chunkZTKGGMKX_cjs.onPptxChartEngine(() => {
    for (const redraw of drawn.values()) redraw();
  });
  const thumbs = Array.from({ length: Math.min(progress.total, chunkTQCABOK2_cjs.PREVIEW_THUMBNAIL_COUNT) }, () => {
    const slot = doc.createElement("div");
    slot.style.background = "var(--office-surface, #fff)";
    slot.style.overflow = "hidden";
    rail.append(slot);
    return slot;
  });
  root.inert = true;
  root.setAttribute("aria-hidden", "true");
  root.dataset.pptxOpeningPreview = "";
  root.style.cssText = "display:grid;justify-items:center;gap:8px;padding:8px;max-width:100%";
  rail.style.cssText = "display:flex;gap:6px;overflow:hidden;max-width:100%";
  root.append(canvas, rail);
  async function addSlide(handler, { slide, index }, checkCurrent, waitForOpeningPaint) {
    const thumb = thumbs[index];
    if (!waitForOpeningPaint && !thumb || size.width <= 0 || size.height <= 0) {
      return;
    }
    const [resolved] = await chunkYKJD2CKV_cjs.resolveImageUrls(handler, [slide]);
    checkCurrent();
    const available = Math.max(1, host.clientWidth - 24);
    const thumbWidth = Math.min(96, (available - 6 * (thumbs.length - 1)) / thumbs.length);
    const thumbnailScale = Math.min(Math.max(1, thumbWidth) / size.width, 56 / size.height);
    const draw = (slot, scale) => {
      const paint = () => {
        slot.replaceChildren(
          chunkZTKGGMKX_cjs.renderSlideStage({
            document: doc,
            slide: resolved ?? slide,
            canvasSize: size,
            mediaDataUrls: /* @__PURE__ */ new Map(),
            registry,
            t,
            scale,
            exposeElementIds: false,
            ...progress.theme?.colorScheme && { colorScheme: progress.theme.colorScheme },
            ...progress.theme?.fontScheme && { fontScheme: progress.theme.fontScheme },
            ...progress.theme?.formatScheme && { formatScheme: progress.theme.formatScheme }
          })
        );
      };
      slot.style.width = `${size.width * scale}px`;
      slot.style.height = `${size.height * scale}px`;
      paint();
      drawn.set(slot, paint);
    };
    if (waitForOpeningPaint) {
      draw(canvas, Math.min(1, available / size.width, 320 / size.height));
      for (const slot of thumbs) {
        slot.style.width = `${size.width * thumbnailScale}px`;
        slot.style.height = `${size.height * thumbnailScale}px`;
      }
      host.append(root);
      await waitForOpeningPaint();
    }
    if (thumb) {
      draw(thumb, thumbnailScale);
      thumb.dataset.pptxPreviewThumbnail = String(index);
    }
  }
  return {
    addSlide,
    dispose: () => {
      unwatchFonts();
      unwatchCharts();
      if (frame !== void 0) view?.cancelAnimationFrame(frame);
      drawn.clear();
      root.remove();
    }
  };
}

exports.makePreview = makePreview;
