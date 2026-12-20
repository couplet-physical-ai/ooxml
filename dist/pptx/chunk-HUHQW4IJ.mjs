import { createElementRendererRegistry, renderSmartArtSvg } from './chunk-AO7Z2CEO.mjs';
import { createEl } from './chunk-KPXR2DB7.mjs';
import { SMARTART_PREVIEW_ELEMENT_WIDTH, SMARTART_PREVIEW_ELEMENT_HEIGHT, buildSmartArtPreviewElement } from './chunk-GDCPAPFH.mjs';

// src/pptx/dom/smartart-insert-preview.ts
function buildSmartArtInsertPreview(doc, t, layout, size) {
  const scale = Math.min(
    size.width / SMARTART_PREVIEW_ELEMENT_WIDTH,
    size.height / SMARTART_PREVIEW_ELEMENT_HEIGHT
  );
  const box = createEl(doc, "div", "pptxv-smartart-option-preview", {
    width: `${Math.round(SMARTART_PREVIEW_ELEMENT_WIDTH * scale)}px`,
    height: `${Math.round(SMARTART_PREVIEW_ELEMENT_HEIGHT * scale)}px`,
    overflow: "hidden",
    pointerEvents: "none",
    position: "relative"
  });
  box.setAttribute("aria-hidden", "true");
  const stage = createEl(doc, "div", void 0, {
    width: `${SMARTART_PREVIEW_ELEMENT_WIDTH}px`,
    height: `${SMARTART_PREVIEW_ELEMENT_HEIGHT}px`,
    transform: `scale(${scale})`,
    transformOrigin: "top left",
    position: "relative"
  });
  box.appendChild(stage);
  const element = buildSmartArtPreviewElement(layout);
  const slide = {
    id: "smartart-preview",
    rId: "smartart-preview",
    slideNumber: 1,
    elements: [element]
  };
  const context = {
    document: doc,
    slide,
    canvasSize: { width: SMARTART_PREVIEW_ELEMENT_WIDTH, height: SMARTART_PREVIEW_ELEMENT_HEIGHT },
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
    registry: createElementRendererRegistry(),
    renderElement: () => null
  };
  const rendered = renderSmartArtSvg(element, 0, context);
  if (rendered) stage.appendChild(rendered);
  return box;
}

export { buildSmartArtInsertPreview };
