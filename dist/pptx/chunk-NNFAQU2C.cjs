'use strict';

var pptx = require('ooxml-core/pptx');

// src/pptx/render/image-background-removal.ts
function percent(value) {
  const pct = Math.round(Math.min(Math.max(value, 0), 1) * 1e6) / 1e4;
  return `${pct}%`;
}
function getImageBackgroundRemoval(element) {
  if (!pptx.isImageLikeElement(element)) {
    return void 0;
  }
  const removal = element.imageEffects?.backgroundRemoval;
  if (!removal) {
    return void 0;
  }
  const { top, bottom, left, right } = removal;
  return {
    retained: { top, bottom, left, right },
    // CSS inset() takes insets from each edge, clockwise from the top.
    clipPath: `inset(${percent(top)} ${percent(1 - right)} ${percent(1 - bottom)} ${percent(left)})`,
    foregroundMarkCount: removal.foregroundMarks?.length ?? 0,
    backgroundMarkCount: removal.backgroundMarks?.length ?? 0,
    prerendered: true
  };
}

exports.getImageBackgroundRemoval = getImageBackgroundRemoval;
