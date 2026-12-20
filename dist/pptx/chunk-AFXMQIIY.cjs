'use strict';

var loadContentHelpers = require('ooxml-core/pptx/editor/loader/load-content-helpers');
var isExternalUrl = require('ooxml-core/pptx/editor/loader/is-external-url');
var tableStyleImagePaths = require('ooxml-core/pptx/editor/loader/table-style-image-paths');
var textFillImagePaths = require('ooxml-core/pptx/editor/loader/text-fill-image-paths');
var elementPatchWalker = require('ooxml-core/pptx/editor/loader/element-patch-walker');
var lazyImageResolution = require('ooxml-core/pptx/editor/loader/lazy-image-resolution');

// src/pptx/loader/presentation-load-resources.ts
function createPresentationLoadResources(handler) {
  const blobUrls = [];
  let committed = false;
  let released = false;
  return {
    blobUrls,
    /** The live viewer now owns the handler and media URLs. */
    commit() {
      committed = true;
    },
    /** Call in finally, after pending asset reads have settled. */
    releaseIfUncommitted() {
      if (committed || released) {
        return;
      }
      released = true;
      handler.dispose();
      for (const url of blobUrls) {
        if (url.startsWith("blob:")) {
          URL.revokeObjectURL(url);
        }
      }
    }
  };
}

// src/pptx/loader/media-element-source.ts
async function resolveMediaElementSource(mediaElement, handler) {
  const mediaPath = mediaElement.mediaPath;
  if (!mediaPath) {
    return { mediaPath: void 0, url: void 0, isBlobUrl: false, missing: true };
  }
  if (isExternalUrl.isExternalUrl(mediaPath)) {
    return { mediaPath, url: mediaPath, isBlobUrl: false, missing: false };
  }
  try {
    const isAudioVideo = mediaElement.mediaType === "audio" || mediaElement.mediaType === "video";
    if (isAudioVideo) {
      const arrayBuffer = await handler.getMediaArrayBuffer(mediaPath);
      if (!arrayBuffer) {
        return { mediaPath, url: void 0, isBlobUrl: false, missing: true };
      }
      const mimeType = mediaElement.mediaMimeType || "application/octet-stream";
      const blobUrl = URL.createObjectURL(new Blob([arrayBuffer], { type: mimeType }));
      return { mediaPath, url: blobUrl, isBlobUrl: true, missing: false };
    }
    const dataUrl = await handler.getImageData(mediaPath);
    if (!dataUrl) {
      return { mediaPath, url: void 0, isBlobUrl: false, missing: true };
    }
    return { mediaPath, url: dataUrl, isBlobUrl: false, missing: false };
  } catch {
    return { mediaPath, url: void 0, isBlobUrl: false, missing: true };
  }
}

// src/pptx/loader/resolve-media-urls.ts
async function resolveMediaUrls(handler, slides, blobUrls) {
  const mediaElements = [];
  for (const slide of slides) {
    loadContentHelpers.collectMediaElements(slide.elements, mediaElements);
  }
  const urls = /* @__PURE__ */ new Map();
  const byPath = /* @__PURE__ */ new Map();
  await Promise.all(
    mediaElements.map(async (mediaElement) => {
      const path = mediaElement.mediaPath;
      if (!path) {
        mediaElement.mediaMissing = true;
        return;
      }
      const mime = mediaElement.mediaType === "audio" || mediaElement.mediaType === "video" ? mediaElement.mediaMimeType || "" : void 0;
      let variants = byPath.get(path);
      if (!variants) byPath.set(path, variants = /* @__PURE__ */ new Map());
      let pending = variants.get(mime);
      if (!pending) {
        pending = resolveMediaElementSource(mediaElement, handler).then((resolved) => {
          if (resolved.url) {
            urls.set(path, resolved.url);
            if (resolved.isBlobUrl) blobUrls.push(resolved.url);
          }
          return resolved.missing;
        });
        variants.set(mime, pending);
      }
      if (await pending) mediaElement.mediaMissing = true;
    })
  );
  const soundPaths = loadContentHelpers.collectAnimationSoundPaths(slides).filter((path) => !urls.has(path));
  await Promise.all(
    soundPaths.map(async (soundPath) => {
      try {
        const arrayBuffer = await handler.getMediaArrayBuffer(soundPath);
        if (arrayBuffer) {
          const blobUrl = URL.createObjectURL(new Blob([arrayBuffer]));
          blobUrls.push(blobUrl);
          urls.set(soundPath, blobUrl);
        }
      } catch {
      }
    })
  );
  return urls;
}

Object.defineProperty(exports, "applyTableCellImagePatches", {
  enumerable: true,
  get: function () { return loadContentHelpers.applyTableCellImagePatches; }
});
Object.defineProperty(exports, "buildInitialGuides", {
  enumerable: true,
  get: function () { return loadContentHelpers.buildInitialGuides; }
});
Object.defineProperty(exports, "collectAnimationSoundPaths", {
  enumerable: true,
  get: function () { return loadContentHelpers.collectAnimationSoundPaths; }
});
Object.defineProperty(exports, "collectImagePaths", {
  enumerable: true,
  get: function () { return loadContentHelpers.collectImagePaths; }
});
Object.defineProperty(exports, "collectMediaElements", {
  enumerable: true,
  get: function () { return loadContentHelpers.collectMediaElements; }
});
Object.defineProperty(exports, "collectTableCellImagePaths", {
  enumerable: true,
  get: function () { return loadContentHelpers.collectTableCellImagePaths; }
});
Object.defineProperty(exports, "applyTableStyleImagePatches", {
  enumerable: true,
  get: function () { return tableStyleImagePaths.applyTableStyleImagePatches; }
});
Object.defineProperty(exports, "collectTableStyleImagePaths", {
  enumerable: true,
  get: function () { return tableStyleImagePaths.collectTableStyleImagePaths; }
});
Object.defineProperty(exports, "applyTextFillBlipPatches", {
  enumerable: true,
  get: function () { return textFillImagePaths.applyTextFillBlipPatches; }
});
Object.defineProperty(exports, "collectTextFillBlipPaths", {
  enumerable: true,
  get: function () { return textFillImagePaths.collectTextFillBlipPaths; }
});
Object.defineProperty(exports, "applyImagePathPatches", {
  enumerable: true,
  get: function () { return elementPatchWalker.applyImagePathPatches; }
});
Object.defineProperty(exports, "walkAndPatchElements", {
  enumerable: true,
  get: function () { return elementPatchWalker.walkAndPatchElements; }
});
Object.defineProperty(exports, "resolveTableCellImageUrls", {
  enumerable: true,
  get: function () { return lazyImageResolution.resolveTableCellImageUrls; }
});
Object.defineProperty(exports, "resolveTableStyleImageUrls", {
  enumerable: true,
  get: function () { return lazyImageResolution.resolveTableStyleImageUrls; }
});
Object.defineProperty(exports, "resolveTextFillBlipUrls", {
  enumerable: true,
  get: function () { return lazyImageResolution.resolveTextFillBlipUrls; }
});
exports.createPresentationLoadResources = createPresentationLoadResources;
exports.resolveMediaElementSource = resolveMediaElementSource;
exports.resolveMediaUrls = resolveMediaUrls;
