'use strict';

// src/pptx/export/html-escape.ts
var TRANSPARENT_PNG = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNgAAIAAAUAAen63NgAAAAASUVORK5CYII=";
function escapeHtml(value) {
  return value.split("&").join("&amp;").split("<").join("&lt;").split(">").join("&gt;").split('"').join("&quot;").split("'").join("&#39;");
}
function safeDataImageSrc(src) {
  if (typeof src !== "string" || !src.startsWith("data:image/")) {
    return TRANSPARENT_PNG;
  }
  return escapeHtml(src);
}

exports.escapeHtml = escapeHtml;
exports.safeDataImageSrc = safeDataImageSrc;
