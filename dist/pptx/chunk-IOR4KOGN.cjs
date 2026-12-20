'use strict';

// src/pptx/render/presentation-print-settings.ts
var HANDOUT_SLIDES_PER_PAGE = [1, 2, 3, 4, 6, 9];
function printPropertiesSlidesPerPage(printProperties) {
  const match = printProperties?.printWhat?.match(/^handouts([123469])$/u);
  return match ? Number.parseInt(match[1], 10) : 1;
}
function printPropertiesFrameSlides(printProperties) {
  return Boolean(printProperties?.frameSlides);
}
function nearestHandoutCount(value) {
  return HANDOUT_SLIDES_PER_PAGE.reduce(
    (best, candidate) => Math.abs(candidate - value) < Math.abs(best - value) ? candidate : best
  );
}
function withFrameSlides(printProperties, value) {
  return { ...printProperties ?? {}, frameSlides: value };
}
function withSlidesPerPage(printProperties, value) {
  const count = nearestHandoutCount(value);
  return { ...printProperties ?? {}, printWhat: `handouts${count}` };
}

exports.printPropertiesFrameSlides = printPropertiesFrameSlides;
exports.printPropertiesSlidesPerPage = printPropertiesSlidesPerPage;
exports.withFrameSlides = withFrameSlides;
exports.withSlidesPerPage = withSlidesPerPage;
