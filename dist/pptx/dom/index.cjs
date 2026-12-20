'use strict';

var chunkZTKGGMKX_cjs = require('../chunk-ZTKGGMKX.cjs');
var chunkRW3O45XF_cjs = require('../chunk-RW3O45XF.cjs');
var chunkSL4YZMC5_cjs = require('../chunk-SL4YZMC5.cjs');
var chunkYCZ6I3OF_cjs = require('../chunk-YCZ6I3OF.cjs');
var chunkSAW5MK3X_cjs = require('../chunk-SAW5MK3X.cjs');
require('../chunk-TQCABOK2.cjs');
require('../chunk-WB5OUFFX.cjs');
require('../chunk-O774OA4W.cjs');
require('../chunk-GSZCPUCF.cjs');
var chunkYKJD2CKV_cjs = require('../chunk-YKJD2CKV.cjs');
require('../chunk-DGZ65XEZ.cjs');
require('../chunk-6LAV7QXT.cjs');
require('../chunk-OUZ46KJO.cjs');
require('../chunk-NNFAQU2C.cjs');
require('../chunk-EAZ7FO4E.cjs');
require('../chunk-JKIRL6YJ.cjs');
require('../chunk-GLPYTOQG.cjs');
require('../chunk-2UF7LPUU.cjs');
require('../chunk-IFTSGHU2.cjs');
require('../chunk-RAJSISPT.cjs');
require('../chunk-VF3VZ76J.cjs');
require('../chunk-AG5KC57I.cjs');
require('../chunk-H2E3V352.cjs');
require('../chunk-ZNJIQQX4.cjs');
require('../chunk-2IHRYW64.cjs');
require('../chunk-AKYE7XND.cjs');
require('../chunk-X2UAJEJJ.cjs');
require('../chunk-J6YMDSLU.cjs');
require('../chunk-VPL3FOZA.cjs');
require('../chunk-OCRITRAE.cjs');
require('../chunk-52LKIMK3.cjs');
require('../chunk-EUPLKPTJ.cjs');
require('../chunk-UGSHCUGS.cjs');
var chunkPUUOGGFU_cjs = require('../chunk-PUUOGGFU.cjs');
require('../chunk-JRDBDVHA.cjs');
require('../chunk-ANJCNHMY.cjs');
require('../chunk-WICUYWD3.cjs');
require('../chunk-QEUPLALE.cjs');
require('../chunk-FMUIMOOR.cjs');
require('../chunk-AATKGZ5D.cjs');
require('../chunk-HYGD5VKD.cjs');
require('../chunk-RJOR6XNG.cjs');
require('../chunk-RC3VAESC.cjs');
require('../chunk-XENKDXY6.cjs');
require('../chunk-BI5RL2PV.cjs');
require('../chunk-T7ZAVLEE.cjs');
require('../chunk-YKQC6SDC.cjs');
require('../chunk-W3X2UVYQ.cjs');
require('../chunk-IRNHCNLL.cjs');
require('../chunk-YLDAB7ZK.cjs');
require('../chunk-IOR4KOGN.cjs');
require('../chunk-X7FS7XHU.cjs');
require('../chunk-JX53WK77.cjs');
require('../chunk-6LJ6INEY.cjs');
require('../chunk-NTXHQHCS.cjs');
require('../chunk-JJP5HOLA.cjs');
require('../chunk-D6R2IIWS.cjs');
require('../chunk-OS7OGEUG.cjs');
require('../chunk-76RHZUC6.cjs');
require('../chunk-P27CIE4O.cjs');
require('../chunk-RVSFPUF4.cjs');
require('../chunk-REBRQWZA.cjs');
require('../chunk-HTLGCYNA.cjs');
require('../chunk-QAK4BGPO.cjs');
require('../chunk-POUQZENC.cjs');
require('../chunk-WB25PCHQ.cjs');
require('../chunk-CDTKROEH.cjs');
require('../chunk-ZJFN5POF.cjs');
require('../chunk-FQUX6AUU.cjs');
require('../chunk-ILK3L4ZV.cjs');
require('../chunk-USBRSEJK.cjs');
require('../chunk-LPX27W27.cjs');
require('../chunk-JKGLWPHS.cjs');
require('../chunk-JUW2EXXO.cjs');
var chunk23WEOWLT_cjs = require('../chunk-23WEOWLT.cjs');
require('../chunk-BREQNIQL.cjs');
require('../chunk-KCPJIUXR.cjs');
require('../chunk-G4WRLFMJ.cjs');
require('../chunk-TZF262D7.cjs');
require('../chunk-FI2ATACZ.cjs');
require('../chunk-HJ3JZXOL.cjs');
require('../chunk-73IDQGYI.cjs');
require('../chunk-3CYWRMYZ.cjs');
require('../chunk-EW5DW5KR.cjs');
require('../chunk-FGKPZFLL.cjs');
require('../chunk-UPN5FFKP.cjs');
require('../chunk-PC43NNDU.cjs');
require('../chunk-FSWLN7FH.cjs');
require('../chunk-YEHR47HA.cjs');
require('../chunk-3NTAMS6R.cjs');
require('../chunk-3CBZLIWH.cjs');
var chunkAFXMQIIY_cjs = require('../chunk-AFXMQIIY.cjs');
var chunk25XJVNO6_cjs = require('../chunk-25XJVNO6.cjs');
require('../chunk-T4QQARNZ.cjs');
require('../chunk-APU4MA52.cjs');
require('../chunk-3RIGT7H6.cjs');
require('../chunk-PBZWDEXQ.cjs');
var pptx = require('ooxml-core/pptx');

// src/pptx/dom/comment-markers.ts
function appendCommentMarkers(doc, stage, comments, canvasSize, t, onMarkerClick) {
  if (comments.length === 0) {
    return;
  }
  const overlay = chunkSAW5MK3X_cjs.createEl(doc, "div", "pptxv-comment-markers", {
    position: "absolute",
    inset: "0",
    pointerEvents: "none",
    zIndex: "45"
  });
  const markers = chunkYKJD2CKV_cjs.buildCommentMarkers(
    comments,
    canvasSize.width,
    canvasSize.height,
    t("pptx.comments.unknownAuthor")
  );
  for (const marker of markers) {
    const dot = chunkSAW5MK3X_cjs.createEl(doc, "button", "pptxv-comment-marker", {
      position: "absolute",
      left: `${marker.x - chunkYKJD2CKV_cjs.COMMENT_MARKER_SIZE / 2}px`,
      top: `${marker.y - chunkYKJD2CKV_cjs.COMMENT_MARKER_SIZE / 2}px`,
      width: `${chunkYKJD2CKV_cjs.COMMENT_MARKER_SIZE}px`,
      height: `${chunkYKJD2CKV_cjs.COMMENT_MARKER_SIZE}px`,
      display: "flex",
      alignItems: "center",
      justifyContent: "center",
      padding: "0",
      pointerEvents: "auto",
      cursor: "pointer",
      borderRadius: "50%",
      background: "rgba(255, 165, 0, 0.9)",
      border: "2px solid #fff",
      boxShadow: "0 1px 3px rgba(0, 0, 0, 0.3)",
      fontSize: "10px",
      fontWeight: "700",
      lineHeight: "1",
      color: "#fff"
    });
    dot.type = "button";
    dot.title = marker.title;
    dot.setAttribute("aria-label", marker.title);
    dot.dataset.pptxCommentMarker = marker.commentId;
    dot.textContent = marker.label;
    dot.addEventListener(
      "click",
      (event) => chunkYKJD2CKV_cjs.activateCommentMarker(event, () => onMarkerClick?.(marker.commentId))
    );
    overlay.appendChild(dot);
  }
  stage.appendChild(overlay);
}

// src/pptx/dom/presentation-rerender.ts
function findRenderable(elements, id) {
  for (const [index, element] of elements.entries()) {
    if (element.id === id) {
      return { element, zIndex: index };
    }
    if (element.type === "group") {
      const nested = findRenderable(element.children ?? [], id);
      if (nested) {
        return nested;
      }
    }
  }
  return void 0;
}
function findElementNode(root, id) {
  for (const node of root.querySelectorAll("[data-element-id]")) {
    if (node.dataset.elementId === id) {
      return node;
    }
  }
  return null;
}
function reRenderPresentationElements(context, stage, ids) {
  for (const id of ids) {
    const found = findRenderable(context.slide.elements, id);
    const old = findElementNode(stage, id);
    if (!found || !old) {
      continue;
    }
    const fresh = context.renderElement(found.element, found.zIndex);
    if (!fresh) {
      continue;
    }
    if (found.element.type === "chart" || found.element.type === "smartArt") {
      chunkRW3O45XF_cjs.adoptChartPixelSubscription(fresh, old);
      old.replaceChildren(...Array.from(fresh.childNodes));
    } else {
      chunkRW3O45XF_cjs.disposeChartPixelSubscriptions(old);
      chunkYKJD2CKV_cjs.disposeMediaControlBars(old);
      old.replaceWith(fresh);
    }
  }
}
async function loadPresentation(buffer, options) {
  const handler = new pptx.PptxHandler();
  const blobUrls = [];
  const onSlideLoaded = options?.onSlideLoaded;
  let earlyMedia;
  try {
    const parsed = await handler.load(buffer, {
      recoveryCopy: options?.recoveryCopy,
      allowExternalImages: options?.allowExternalImages,
      maxUncompressedBytes: options?.maxUncompressedBytes,
      limits: options?.limits,
      onSlidesParsed: (progress) => {
        options?.onSlidesParsed?.(progress);
        const urls = chunkAFXMQIIY_cjs.resolveMediaUrls(handler, progress.slides, blobUrls);
        void urls.catch(() => void 0);
        earlyMedia = { slides: progress.slides, urls };
      },
      ...onSlideLoaded && { onSlideLoaded: (progress) => onSlideLoaded(handler, progress) }
    });
    const getImageData = (path) => handler.getImageData(path);
    if (earlyMedia && earlyMedia.slides !== parsed.slides) {
      await earlyMedia.urls.catch(() => void 0);
      revokeBlobUrls(blobUrls);
      blobUrls.length = 0;
    }
    const mediaDataUrls = await (earlyMedia?.slides === parsed.slides ? earlyMedia.urls : chunkAFXMQIIY_cjs.resolveMediaUrls(handler, parsed.slides, blobUrls));
    const imageResolvedSlides = await chunkYKJD2CKV_cjs.resolveImageUrls(handler, parsed.slides);
    const tableCellResolvedSlides = await chunkAFXMQIIY_cjs.resolveTableCellImageUrls(
      imageResolvedSlides,
      getImageData
    );
    const tableStyleMap = await chunkAFXMQIIY_cjs.resolveTableStyleImageUrls(parsed.tableStyleMap, getImageData);
    const slides = await chunkAFXMQIIY_cjs.resolveTextFillBlipUrls(tableCellResolvedSlides, getImageData);
    if (chunkZTKGGMKX_cjs.deckHasPptxCharts(slides)) await chunkZTKGGMKX_cjs.loadPptxChartEngine().catch(() => void 0);
    return {
      handler,
      slides,
      sections: parsed.sections ?? [],
      presentationProperties: parsed.presentationProperties ?? {},
      viewProperties: parsed.viewProperties,
      headerFooter: parsed.headerFooter ?? {},
      firstSlideNumber: parsed.firstSlideNumber,
      coreProperties: parsed.coreProperties,
      appProperties: parsed.appProperties,
      customProperties: parsed.customProperties ?? [],
      customShows: parsed.customShows ?? [],
      modernCommentAuthors: parsed.modernCommentAuthors ?? [],
      commentAuthors: parsed.commentAuthors ?? [],
      embeddedFonts: parsed.embeddedFonts ?? [],
      signatures: parsed.signatures,
      isPasswordProtected: parsed.isPasswordProtected ?? false,
      canvasSize: {
        width: parsed.width ?? chunk23WEOWLT_cjs.DEFAULT_CANVAS_WIDTH,
        height: parsed.height ?? chunk23WEOWLT_cjs.DEFAULT_CANVAS_HEIGHT
      },
      mediaDataUrls,
      colorScheme: parsed.theme?.colorScheme,
      fontScheme: parsed.theme?.fontScheme,
      formatScheme: parsed.theme?.formatScheme,
      themeName: parsed.theme?.name,
      tagCollections: parsed.tags ?? [],
      tableStyleMap,
      tableStylesDefaultId: parsed.tableStylesDefaultId,
      slideMasters: parsed.slideMasters ?? [],
      themeOptions: parsed.themeOptions ?? [],
      notesMaster: parsed.notesMaster,
      handoutMaster: parsed.handoutMaster,
      hasMacros: parsed.hasMacros ?? false,
      modifyVerifier: parsed.modifyVerifier,
      warnings: parsed.warnings ?? [],
      slideSize: typeof parsed.widthEmu === "number" && typeof parsed.heightEmu === "number" && parsed.widthEmu > 0 && parsed.heightEmu > 0 ? {
        widthEmu: parsed.widthEmu,
        heightEmu: parsed.heightEmu,
        type: parsed.slideSizeType ?? ""
      } : void 0,
      notesCanvasSize: typeof parsed.notesWidthEmu === "number" && typeof parsed.notesHeightEmu === "number" && parsed.notesWidthEmu > 0 && parsed.notesHeightEmu > 0 ? {
        width: Math.round(parsed.notesWidthEmu / 9525),
        height: Math.round(parsed.notesHeightEmu / 9525)
      } : void 0,
      blobUrls
    };
  } catch (error) {
    await earlyMedia?.urls.catch(() => void 0);
    revokeBlobUrls(blobUrls);
    handler.dispose();
    throw error;
  }
}
function revokeBlobUrls(urls) {
  for (const url of urls) {
    if (url.startsWith("blob:")) {
      URL.revokeObjectURL(url);
    }
  }
}

Object.defineProperty(exports, "appendRunContent", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.appendRunContent; }
});
Object.defineProperty(exports, "applyMediaPresentingState", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.applyMediaPresentingState; }
});
Object.defineProperty(exports, "buildActiveXControlsOverlay", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.buildActiveXControlsOverlay; }
});
Object.defineProperty(exports, "buildOleIcon", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.buildOleIcon; }
});
Object.defineProperty(exports, "buildReflectionMirrorContent", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.buildReflectionMirrorContent; }
});
Object.defineProperty(exports, "buildStrokeSvg", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.buildStrokeSvg; }
});
Object.defineProperty(exports, "createDefaultRegistry", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.createDefaultRegistry; }
});
Object.defineProperty(exports, "createLazyChartRegistry", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.createLazyChartRegistry; }
});
Object.defineProperty(exports, "deckHasPptxCharts", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.deckHasPptxCharts; }
});
Object.defineProperty(exports, "disposePptxRenderStage", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.disposePptxRenderStage; }
});
Object.defineProperty(exports, "enableTableResize", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.enableTableResize; }
});
Object.defineProperty(exports, "getGlyphOutline", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.getGlyphOutline; }
});
Object.defineProperty(exports, "getShapeFillStrokeStyle", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.getShapeFillStrokeStyle; }
});
Object.defineProperty(exports, "getTextBlockStyle", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.getTextBlockStyle; }
});
Object.defineProperty(exports, "glyphOutlineFontCache", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.glyphOutlineFontCache; }
});
Object.defineProperty(exports, "hasPptxCharts", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.hasPptxCharts; }
});
Object.defineProperty(exports, "loadPptxChartEngine", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.loadPptxChartEngine; }
});
Object.defineProperty(exports, "markAbuttingEdgeBleed", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.markAbuttingEdgeBleed; }
});
Object.defineProperty(exports, "onPptxChartEngine", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.onPptxChartEngine; }
});
Object.defineProperty(exports, "pptxChartEngine", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.pptxChartEngine; }
});
Object.defineProperty(exports, "registerExtraRenderers", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.registerExtraRenderers; }
});
Object.defineProperty(exports, "registerRichMediaRenderers", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.registerRichMediaRenderers; }
});
Object.defineProperty(exports, "registerTableChartRenderers", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.registerTableChartRenderers; }
});
Object.defineProperty(exports, "renderConnectorElement", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.renderConnectorElement; }
});
Object.defineProperty(exports, "renderContentPartElement", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.renderContentPartElement; }
});
Object.defineProperty(exports, "renderEquations", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.renderEquations; }
});
Object.defineProperty(exports, "renderExtrusionOverlay", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.renderExtrusionOverlay; }
});
Object.defineProperty(exports, "renderGroupElement", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.renderGroupElement; }
});
Object.defineProperty(exports, "renderHollowHitOutline", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.renderHollowHitOutline; }
});
Object.defineProperty(exports, "renderImageElement", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.renderImageElement; }
});
Object.defineProperty(exports, "renderInkElement", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.renderInkElement; }
});
Object.defineProperty(exports, "renderLazyChartElement", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.renderLazyChartElement; }
});
Object.defineProperty(exports, "renderMediaElement", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.renderMediaElement; }
});
Object.defineProperty(exports, "renderModel3dElement", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.renderModel3dElement; }
});
Object.defineProperty(exports, "renderOleElement", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.renderOleElement; }
});
Object.defineProperty(exports, "renderPlaceholderElement", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.renderPlaceholderElement; }
});
Object.defineProperty(exports, "renderReflectionOverlay", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.renderReflectionOverlay; }
});
Object.defineProperty(exports, "renderShapeFillLayer", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.renderShapeFillLayer; }
});
Object.defineProperty(exports, "renderShapeFillOverlay", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.renderShapeFillOverlay; }
});
Object.defineProperty(exports, "renderShapeFilterDefs", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.renderShapeFilterDefs; }
});
Object.defineProperty(exports, "renderShapeSubpathFillOverlay", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.renderShapeSubpathFillOverlay; }
});
Object.defineProperty(exports, "renderSlideStage", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.renderSlideStage; }
});
Object.defineProperty(exports, "renderStrokeOutline", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.renderStrokeOutline; }
});
Object.defineProperty(exports, "renderTableElement", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.renderTableElement; }
});
Object.defineProperty(exports, "renderTextBlock", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.renderTextBlock; }
});
Object.defineProperty(exports, "renderTextShapeElement", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.renderTextShapeElement; }
});
Object.defineProperty(exports, "renderWarpedText", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.renderWarpedText; }
});
Object.defineProperty(exports, "renderZoomElement", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.renderZoomElement; }
});
Object.defineProperty(exports, "stripAbuttingEdgeBleeds", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.stripAbuttingEdgeBleeds; }
});
Object.defineProperty(exports, "wireMediaFullscreenOverlay", {
  enumerable: true,
  get: function () { return chunkZTKGGMKX_cjs.wireMediaFullscreenOverlay; }
});
Object.defineProperty(exports, "CHART_FORMAT_REQUEST_EVENT", {
  enumerable: true,
  get: function () { return chunkRW3O45XF_cjs.CHART_FORMAT_REQUEST_EVENT; }
});
Object.defineProperty(exports, "attachChartEditing", {
  enumerable: true,
  get: function () { return chunkRW3O45XF_cjs.attachChartEditing; }
});
Object.defineProperty(exports, "createChartTitleEditor", {
  enumerable: true,
  get: function () { return chunkRW3O45XF_cjs.createChartTitleEditor; }
});
Object.defineProperty(exports, "renderChartElement", {
  enumerable: true,
  get: function () { return chunkRW3O45XF_cjs.renderChartElement; }
});
Object.defineProperty(exports, "renderChartSvgElement", {
  enumerable: true,
  get: function () { return chunkRW3O45XF_cjs.renderChartSvgElement; }
});
Object.defineProperty(exports, "resolveChartPalette", {
  enumerable: true,
  get: function () { return chunkRW3O45XF_cjs.resolveChartPalette; }
});
Object.defineProperty(exports, "buildSmartArtInsertPreview", {
  enumerable: true,
  get: function () { return chunkSL4YZMC5_cjs.buildSmartArtInsertPreview; }
});
Object.defineProperty(exports, "SMARTART_SVG_STYLE", {
  enumerable: true,
  get: function () { return chunkYCZ6I3OF_cjs.SMARTART_SVG_STYLE; }
});
Object.defineProperty(exports, "appendSvgTextLines", {
  enumerable: true,
  get: function () { return chunkYCZ6I3OF_cjs.appendSvgTextLines; }
});
Object.defineProperty(exports, "buildSmartArtFallbackSvg", {
  enumerable: true,
  get: function () { return chunkYCZ6I3OF_cjs.buildSmartArtFallbackSvg; }
});
Object.defineProperty(exports, "buildSvgGradientDefs", {
  enumerable: true,
  get: function () { return chunkYCZ6I3OF_cjs.buildSvgGradientDefs; }
});
Object.defineProperty(exports, "createElementRendererRegistry", {
  enumerable: true,
  get: function () { return chunkYCZ6I3OF_cjs.createElementRendererRegistry; }
});
Object.defineProperty(exports, "enableSmartArtEditing", {
  enumerable: true,
  get: function () { return chunkYCZ6I3OF_cjs.enableSmartArtEditing; }
});
Object.defineProperty(exports, "renderSmartArt3DElement", {
  enumerable: true,
  get: function () { return chunkYCZ6I3OF_cjs.renderSmartArt3DElement; }
});
Object.defineProperty(exports, "renderSmartArtElement", {
  enumerable: true,
  get: function () { return chunkYCZ6I3OF_cjs.renderSmartArtElement; }
});
Object.defineProperty(exports, "renderSmartArtSvg", {
  enumerable: true,
  get: function () { return chunkYCZ6I3OF_cjs.renderSmartArtSvg; }
});
Object.defineProperty(exports, "applyStyleMap", {
  enumerable: true,
  get: function () { return chunkSAW5MK3X_cjs.applyStyleMap; }
});
Object.defineProperty(exports, "applyThreeViewTextStyle", {
  enumerable: true,
  get: function () { return chunkSAW5MK3X_cjs.applyThreeViewTextStyle; }
});
Object.defineProperty(exports, "collectThreeViews", {
  enumerable: true,
  get: function () { return chunkSAW5MK3X_cjs.collectThreeViews; }
});
Object.defineProperty(exports, "composeTransforms", {
  enumerable: true,
  get: function () { return chunkSAW5MK3X_cjs.composeTransforms; }
});
Object.defineProperty(exports, "createEl", {
  enumerable: true,
  get: function () { return chunkSAW5MK3X_cjs.createEl; }
});
Object.defineProperty(exports, "createSvgEl", {
  enumerable: true,
  get: function () { return chunkSAW5MK3X_cjs.createSvgEl; }
});
Object.defineProperty(exports, "isChart3DEditable", {
  enumerable: true,
  get: function () { return chunkSAW5MK3X_cjs.isChart3DEditable; }
});
Object.defineProperty(exports, "mountThreeViewInto", {
  enumerable: true,
  get: function () { return chunkSAW5MK3X_cjs.mountThreeViewInto; }
});
Object.defineProperty(exports, "rendering3DFlagsOf", {
  enumerable: true,
  get: function () { return chunkSAW5MK3X_cjs.rendering3DFlagsOf; }
});
Object.defineProperty(exports, "selectedChartPartOf", {
  enumerable: true,
  get: function () { return chunkSAW5MK3X_cjs.selectedChartPartOf; }
});
Object.defineProperty(exports, "setSvgAttrs", {
  enumerable: true,
  get: function () { return chunkSAW5MK3X_cjs.setSvgAttrs; }
});
Object.defineProperty(exports, "takeReusableThreeView", {
  enumerable: true,
  get: function () { return chunkSAW5MK3X_cjs.takeReusableThreeView; }
});
Object.defineProperty(exports, "wireChartThreeViewEvents", {
  enumerable: true,
  get: function () { return chunkSAW5MK3X_cjs.wireChartThreeViewEvents; }
});
Object.defineProperty(exports, "withReusableThreeViews", {
  enumerable: true,
  get: function () { return chunkSAW5MK3X_cjs.withReusableThreeViews; }
});
Object.defineProperty(exports, "buildEmbeddedFontStyles", {
  enumerable: true,
  get: function () { return chunkYKJD2CKV_cjs.buildEmbeddedFontStyles; }
});
Object.defineProperty(exports, "buildFieldSubstitutionContext", {
  enumerable: true,
  get: function () { return chunkYKJD2CKV_cjs.buildFieldSubstitutionContext; }
});
Object.defineProperty(exports, "releasePptxRenderCaches", {
  enumerable: true,
  get: function () { return chunkYKJD2CKV_cjs.releasePptxRenderCaches; }
});
Object.defineProperty(exports, "renderChartViewModelSvg", {
  enumerable: true,
  get: function () { return chunkPUUOGGFU_cjs.renderChartViewModelSvg; }
});
Object.defineProperty(exports, "resolveMediaUrls", {
  enumerable: true,
  get: function () { return chunkAFXMQIIY_cjs.resolveMediaUrls; }
});
Object.defineProperty(exports, "createTranslator", {
  enumerable: true,
  get: function () { return chunk25XJVNO6_cjs.createTranslator; }
});
exports.appendCommentMarkers = appendCommentMarkers;
exports.loadPresentation = loadPresentation;
exports.reRenderPresentationElements = reRenderPresentationElements;
exports.revokeBlobUrls = revokeBlobUrls;
