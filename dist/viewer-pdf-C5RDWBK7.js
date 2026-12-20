import { exportPageSvg, rasterizePage } from './chunk-MXWMEUZM.js';
import { prepareVisioCharts, drawingFontFamily } from './chunk-C5DN3TI4.js';
import './chunk-NAKEBNZ7.js';
import './chunk-WC5W64BE.js';
import { PdfFontSet, collectSvgImages, convertSvgPage, PdfVectorPage, buildVectorPdf } from 'ooxml-core/pdf/write';

// src/export/pdf-image.ts
async function deflate(bytes, view) {
  let Compression = view.CompressionStream;
  if (!Compression) return;
  let stream = new Blob([Uint8Array.from(bytes)]).stream().pipeThrough(new Compression("deflate"));
  return new Uint8Array(await new Response(stream).arrayBuffer());
}
async function rgbaToPdfImage(rgba, width, height, view) {
  let rgb = new Uint8Array(width * height * 3), alpha = new Uint8Array(width * height), translucent = false;
  for (let pixel = 0; pixel < width * height; pixel++)
    rgb[pixel * 3] = rgba[pixel * 4], rgb[pixel * 3 + 1] = rgba[pixel * 4 + 1], rgb[pixel * 3 + 2] = rgba[pixel * 4 + 2], alpha[pixel] = rgba[pixel * 4 + 3], alpha[pixel] !== 255 && (translucent = true);
  let packed = await deflate(rgb, view), packedAlpha = translucent ? await deflate(alpha, view) : void 0;
  return {
    width,
    height,
    data: packed ?? rgb,
    ...packed ? { filter: "FlateDecode" } : {},
    ...translucent ? {
      alpha: {
        data: packedAlpha ?? alpha,
        ...packedAlpha ? { filter: "FlateDecode" } : {}
      }
    } : {}
  };
}
async function drawableToPdfImage(doc, source, naturalWidth, naturalHeight, maxSide = 2048) {
  let view = doc.defaultView;
  if (!(!view || !(naturalWidth > 0 && naturalHeight > 0)))
    try {
      let scale = Math.min(1, maxSide / Math.max(naturalWidth, naturalHeight, 1)), width = Math.max(1, Math.round(naturalWidth * scale)), height = Math.max(1, Math.round(naturalHeight * scale)), canvas = doc.createElement("canvas");
      canvas.width = width, canvas.height = height;
      let context = canvas.getContext("2d");
      if (!context) return;
      context.drawImage(source, 0, 0, width, height);
      let rgba = context.getImageData(0, 0, width, height).data;
      return await rgbaToPdfImage(rgba, width, height, view);
    } catch {
      return;
    }
}
async function decodePdfImage(doc, href, maxSide = 2048) {
  let view = doc.defaultView;
  if (!(!view || !(href.startsWith("data:image/") || href.startsWith("blob:"))))
    try {
      let image = new view.Image();
      return await new Promise((resolve, reject) => {
        image.onload = () => resolve(), image.onerror = () => reject(new Error("picture")), image.src = href;
      }), await drawableToPdfImage(doc, image, image.naturalWidth, image.naturalHeight, maxSide);
    } catch {
      return;
    }
}

// src/visio/viewer-pdf.ts
var MAX_PAGES = 2e3, MAX_IMAGES_PER_PAGE = 500;
function pdfPageIndexes(model, options = {}) {
  let foreground = model.pages.flatMap((page, index) => page.isBackground ? [] : [index]);
  if (options.scope === "current") {
    let index = options.pageIndex ?? -1;
    return foreground.includes(index) ? [index] : [];
  }
  let from = Math.max(1, Math.floor(options.from ?? 1)), to = Math.min(foreground.length, Math.floor(options.to ?? foreground.length));
  return foreground.slice(from - 1, to).slice(0, MAX_PAGES);
}
async function exportDocumentPdfDetailed(doc, model, options = {}) {
  let indexes = pdfPageIndexes(model, options);
  if (!indexes.length) throw new Error("The drawing has no foreground pages to export.");
  await prepareVisioCharts(model)?.catch(() => {
  });
  let fontSet = new PdfFontSet(options.fonts), pages = [], reports = [];
  for (let index of indexes) {
    let source = model.pages[index], exported = exportPageSvg(model, index), parsed = new DOMParser().parseFromString(exported.svg, "image/svg+xml").documentElement, hrefs = collectSvgImages(parsed).slice(0, MAX_IMAGES_PER_PAGE), images = /* @__PURE__ */ new Map();
    for (let href of hrefs) {
      let decoded = await decodePdfImage(doc, href);
      decoded && images.set(href, decoded);
    }
    let converted = convertSvgPage(
      parsed,
      exported.width,
      exported.height,
      images,
      fontSet,
      drawingFontFamily
    );
    if (converted.page) {
      pages.push(converted.page), reports.push({
        index,
        name: source.name,
        mode: "vector",
        fallback: [],
        degraded: converted.degraded
      });
      continue;
    }
    let canvas = await rasterizePage(doc, model, index), jpeg = await new Promise(
      (resolve, reject) => canvas.toBlob(
        (blob) => blob ? resolve(blob) : reject(new Error("picture")),
        "image/jpeg",
        0.92
      )
    ), page = new PdfVectorPage(exported.width * 72, exported.height * 72);
    page.save(), page.concat([page.width, 0, 0, page.height, 0, 0]), page.drawImage({
      width: canvas.width,
      height: canvas.height,
      data: new Uint8Array(await jpeg.arrayBuffer()),
      filter: "DCTDecode"
    }), page.restore(), pages.push(page), reports.push({
      index,
      name: source.name,
      mode: "picture",
      fallback: converted.fallback,
      degraded: []
    });
  }
  let bytes = buildVectorPdf(pages), families = new Set((options.fonts ?? []).map((file) => file.family)), embedded = new Set(
    pages.flatMap((page) => [...page.embeddedFonts.values()].map((font) => font.family))
  );
  return {
    blob: new Blob([bytes], { type: "application/pdf" }),
    pages: reports,
    embeddedFonts: [...embedded],
    refusedFonts: [...families].filter(
      (family) => !fontSet.fonts.some((font) => font.family === family)
    )
  };
}
async function exportDocumentPdf(doc, model, options = {}) {
  return (await exportDocumentPdfDetailed(doc, model, options)).blob;
}

export { exportDocumentPdf, exportDocumentPdfDetailed, pdfPageIndexes };
