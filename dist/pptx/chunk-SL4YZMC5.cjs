'use strict';

var chunkYCZ6I3OF_cjs = require('./chunk-YCZ6I3OF.cjs');
var chunkSAW5MK3X_cjs = require('./chunk-SAW5MK3X.cjs');
var chunkYKJD2CKV_cjs = require('./chunk-YKJD2CKV.cjs');

// src/pptx/dom/smartart-insert-preview.ts
function buildSmartArtInsertPreview(doc, t, layout, size) {
  const scale = Math.min(
    size.width / chunkYKJD2CKV_cjs.SMARTART_PREVIEW_ELEMENT_WIDTH,
    size.height / chunkYKJD2CKV_cjs.SMARTART_PREVIEW_ELEMENT_HEIGHT
  );
  const box = chunkSAW5MK3X_cjs.createEl(doc, "div", "pptxv-smartart-option-preview", {
    width: `${Math.round(chunkYKJD2CKV_cjs.SMARTART_PREVIEW_ELEMENT_WIDTH * scale)}px`,
    height: `${Math.round(chunkYKJD2CKV_cjs.SMARTART_PREVIEW_ELEMENT_HEIGHT * scale)}px`,
    overflow: "hidden",
    pointerEvents: "none",
    position: "relative"
  });
  box.setAttribute("aria-hidden", "true");
  const stage = chunkSAW5MK3X_cjs.createEl(doc, "div", void 0, {
    width: `${chunkYKJD2CKV_cjs.SMARTART_PREVIEW_ELEMENT_WIDTH}px`,
    height: `${chunkYKJD2CKV_cjs.SMARTART_PREVIEW_ELEMENT_HEIGHT}px`,
    transform: `scale(${scale})`,
    transformOrigin: "top left",
    position: "relative"
  });
  box.appendChild(stage);
  const element = chunkYKJD2CKV_cjs.buildSmartArtPreviewElement(layout);
  const slide = {
    id: "smartart-preview",
    rId: "smartart-preview",
    slideNumber: 1,
    elements: [element]
  };
  const context = {
    document: doc,
    slide,
    canvasSize: { width: chunkYKJD2CKV_cjs.SMARTART_PREVIEW_ELEMENT_WIDTH, height: chunkYKJD2CKV_cjs.SMARTART_PREVIEW_ELEMENT_HEIGHT },
    scale: 1,
    mediaDataUrls: /* @__PURE__ */ new Map(),
    t,
    smartArt3D: false,
    surfaceChart3D: false,
    barChart3D: false,
    lineChart3D: false,
    areaChart3D: false,
    pieChart3D: false,
    presenting: false,
    registry: chunkYCZ6I3OF_cjs.createElementRendererRegistry(),
    renderElement: () => null
  };
  const rendered = chunkYCZ6I3OF_cjs.renderSmartArtSvg(element, 0, context);
  if (rendered) stage.appendChild(rendered);
  return box;
}

exports.buildSmartArtInsertPreview = buildSmartArtInsertPreview;
