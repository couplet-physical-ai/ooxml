'use strict';

var pptx = require('ooxml-core/pptx');

// src/pptx/render/image-file-insertion.ts
var isPositiveFinite = (value) => Number.isFinite(value) && value > 0;
function createImageElementFromFile(file, canvasSize, signal) {
  const { width: canvasWidth, height: canvasHeight } = canvasSize;
  if (!file.type.startsWith("image/") || file.size === 0 || !isPositiveFinite(canvasWidth) || !isPositiveFinite(canvasHeight) || signal?.aborted || typeof FileReader === "undefined" || typeof Image === "undefined") {
    return Promise.resolve(null);
  }
  return new Promise((resolve) => {
    let reader;
    let image;
    let settled = false;
    const finish = (element) => {
      if (settled) {
        return;
      }
      settled = true;
      signal?.removeEventListener("abort", abort);
      if (reader) {
        reader.onload = reader.onerror = reader.onabort = null;
        if (reader.readyState === 1) {
          reader.abort();
        }
      }
      if (image) {
        image.onload = image.onerror = null;
        image.removeAttribute("src");
      }
      resolve(element);
    };
    const abort = () => finish(null);
    try {
      reader = new FileReader();
      reader.onerror = reader.onabort = abort;
      reader.onload = () => {
        const dataUrl = reader?.result;
        if (typeof dataUrl !== "string" || !dataUrl.startsWith("data:image/")) {
          finish(null);
          return;
        }
        try {
          image = new Image();
          image.onerror = abort;
          image.onload = () => {
            const naturalWidth = image.naturalWidth;
            const naturalHeight = image.naturalHeight;
            if (!isPositiveFinite(naturalWidth) || !isPositiveFinite(naturalHeight)) {
              finish(null);
              return;
            }
            const scale = Math.min(1, canvasWidth / naturalWidth, canvasHeight / naturalHeight);
            const width = naturalWidth * scale;
            const height = naturalHeight * scale;
            if (!isPositiveFinite(width) || !isPositiveFinite(height)) {
              finish(null);
              return;
            }
            finish(
              pptx.createImageElement(dataUrl, {
                x: (canvasWidth - width) / 2,
                y: (canvasHeight - height) / 2,
                width,
                height
              })
            );
          };
          image.src = dataUrl;
        } catch {
          finish(null);
        }
      };
      signal?.addEventListener("abort", abort, { once: true });
      reader.readAsDataURL(file);
    } catch {
      finish(null);
    }
  });
}

exports.createImageElementFromFile = createImageElementFromFile;
