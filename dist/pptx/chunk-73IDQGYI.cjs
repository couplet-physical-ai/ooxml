'use strict';

// src/pptx/export/pdf-page-size.ts
var A4_PT_W = 841.89;
var A4_PT_H = 595.28;
function pdfOrientation(w, h) {
  return w > h ? "landscape" : "portrait";
}
function pdfPageSize(w, h) {
  const orientation = pdfOrientation(w, h);
  if (orientation === "landscape") {
    return { width: A4_PT_W, height: A4_PT_H, orientation };
  }
  return { width: A4_PT_H, height: A4_PT_W, orientation };
}
function sanitizeFileName(name) {
  return name.replace(/[\\/:*?"<>|\x00-\x1F]/gu, "_");
}
function slideFileName(baseName, index, ext) {
  return `${baseName}-${index}.${ext}`;
}

exports.pdfOrientation = pdfOrientation;
exports.pdfPageSize = pdfPageSize;
exports.sanitizeFileName = sanitizeFileName;
exports.slideFileName = slideFileName;
