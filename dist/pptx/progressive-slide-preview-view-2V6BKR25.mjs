import { createLazyChartRegistry, onPptxChartEngine, renderSlideStage } from './chunk-VNIDKZJ3.mjs';
import './chunk-FDHISSLG.mjs';
import './chunk-AO7Z2CEO.mjs';
import './chunk-KPXR2DB7.mjs';
import { PREVIEW_THUMBNAIL_COUNT } from './chunk-SF222PSP.mjs';
import './chunk-GY6NTFJV.mjs';
import './chunk-RYLQXMMA.mjs';
import './chunk-KCCUHRXU.mjs';
import { resolveImageUrls } from './chunk-GDCPAPFH.mjs';
import './chunk-2AL76BMG.mjs';
import './chunk-PWCOZQNR.mjs';
import './chunk-2727S7MT.mjs';
import './chunk-WZPWDFZX.mjs';
import './chunk-YNZE746P.mjs';
import './chunk-UW3SYYGC.mjs';
import './chunk-TR3UU5CV.mjs';
import './chunk-CYGGYZUG.mjs';
import './chunk-4P3ZI4RJ.mjs';
import './chunk-MPAGKGIO.mjs';
import './chunk-IEDQRPN3.mjs';
import './chunk-HNJKP3OP.mjs';
import './chunk-6DMH3WXC.mjs';
import './chunk-GTZZYWPE.mjs';
import './chunk-MNEZYV7R.mjs';
import './chunk-WK3CT4IH.mjs';
import './chunk-A3VCNIRB.mjs';
import './chunk-3XWQEVGJ.mjs';
import './chunk-STHIUO2J.mjs';
import './chunk-INTTZIPR.mjs';
import './chunk-APQ3OOAT.mjs';
import './chunk-US7QDZQE.mjs';
import './chunk-IRN2A34I.mjs';
import './chunk-Z66NPMYH.mjs';
import './chunk-UXQIW4KB.mjs';
import './chunk-TIYEJGXE.mjs';
import './chunk-JZP2EHXC.mjs';
import './chunk-YHSFDXC2.mjs';
import './chunk-VUL3RJJR.mjs';
import './chunk-DR6UF2LR.mjs';
import './chunk-F7TGQOJQ.mjs';
import './chunk-BTTTFDZY.mjs';
import './chunk-SC6PWKD6.mjs';
import './chunk-YHPDOBDI.mjs';
import './chunk-SRV6QNGA.mjs';
import './chunk-IRNPFMKV.mjs';
import './chunk-FAW74UET.mjs';
import './chunk-7BHPBO2O.mjs';
import './chunk-QUC7J2WE.mjs';
import './chunk-OV3JDDW2.mjs';
import './chunk-WSR2S2MY.mjs';
import './chunk-GVH4QN7R.mjs';
import './chunk-Y324ZD5N.mjs';
import './chunk-W35S62X4.mjs';
import './chunk-JA7WYSRE.mjs';
import './chunk-V4YMLIGL.mjs';
import './chunk-5S2MKR3D.mjs';
import './chunk-QJ3LIISX.mjs';
import { onFontSetChange } from './chunk-VO6GJIPW.mjs';
import './chunk-PI47Z46K.mjs';
import './chunk-RDOQMXAT.mjs';
import './chunk-26IWUXNF.mjs';
import './chunk-K7CPCR34.mjs';
import './chunk-7OUEDJSN.mjs';
import './chunk-X6TKO7DN.mjs';
import './chunk-SMSCEGAE.mjs';
import './chunk-KAJH2PIU.mjs';
import './chunk-L55MIOBC.mjs';
import './chunk-XAOEDYA5.mjs';
import './chunk-FFMMO5NF.mjs';
import './chunk-T7FRLIDM.mjs';
import './chunk-KMWU4FQQ.mjs';
import './chunk-PRLI7KST.mjs';
import './chunk-URZGBAH5.mjs';
import './chunk-MENDPAXT.mjs';
import './chunk-V67GQWGN.mjs';
import './chunk-Y6R6T37B.mjs';
import './chunk-2V5ATMMB.mjs';
import './chunk-VQJFX45U.mjs';
import './chunk-G5NEBI7N.mjs';
import './chunk-7JBQPQ6G.mjs';
import './chunk-A62C6PSL.mjs';
import './chunk-5VSUIPDX.mjs';
import './chunk-WHUMPYEM.mjs';
import './chunk-IXFG46KB.mjs';
import './chunk-IEAO7N4E.mjs';
import './chunk-CX5XIQJ5.mjs';
import './chunk-5ZUV2A3L.mjs';
import './chunk-52H36IC7.mjs';
import './chunk-RR4BYLJX.mjs';
import './chunk-DQJVHXLR.mjs';
import './chunk-DB3EEHTR.mjs';
import './chunk-DHRTUL3E.mjs';
import './chunk-GS6YX724.mjs';
import './chunk-WBR7ZLRX.mjs';
import './chunk-PM2SOLK3.mjs';
import './chunk-PEDGPFLR.mjs';

// src/pptx/loader/progressive-slide-preview-view.ts
function makePreview(host, t, progress) {
  const doc = host.ownerDocument;
  const view = doc.defaultView;
  const root = doc.createElement("div");
  const canvas = doc.createElement("div");
  const rail = doc.createElement("div");
  const registry = createLazyChartRegistry();
  const size = { width: progress.width, height: progress.height };
  const drawn = /* @__PURE__ */ new Map();
  let frame;
  const unwatchFonts = onFontSetChange(doc.fonts, () => {
    if (frame !== void 0 || !view) return;
    frame = view.requestAnimationFrame(() => {
      frame = void 0;
      for (const redraw of drawn.values()) redraw();
    });
  });
  const unwatchCharts = onPptxChartEngine(() => {
    for (const redraw of drawn.values()) redraw();
  });
  const thumbs = Array.from({ length: Math.min(progress.total, PREVIEW_THUMBNAIL_COUNT) }, () => {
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
    const [resolved] = await resolveImageUrls(handler, [slide]);
    checkCurrent();
    const available = Math.max(1, host.clientWidth - 24);
    const thumbWidth = Math.min(96, (available - 6 * (thumbs.length - 1)) / thumbs.length);
    const thumbnailScale = Math.min(Math.max(1, thumbWidth) / size.width, 56 / size.height);
    const draw = (slot, scale) => {
      const paint = () => {
        slot.replaceChildren(
          renderSlideStage({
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

export { makePreview };
