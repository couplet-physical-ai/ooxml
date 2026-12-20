'use strict';

var chunkPOUQZENC_cjs = require('./chunk-POUQZENC.cjs');

// src/pptx/web-components/picture-ribbon-state.ts
function canEditPicture(element) {
  return chunkPOUQZENC_cjs.canInteractWithElement(element, "select") && !("liveFeed" in element && element.liveFeed);
}
function canProcessPictureRaster(picture) {
  if (picture.svgData || picture.svgPath) return false;
  if (picture.imageDataEdited) return true;
  if (picture.imagePath && (!/\.(?:png|jpe?g)$/iu.test(picture.imagePath) || /^(?:[a-z][a-z\d+.-]*:|\/\/)/iu.test(picture.imagePath)))
    return false;
  return Boolean(
    picture.imagePath || picture.imageData?.startsWith("blob:") || /^data:image\/(?:png|jpe?g);base64,/iu.test(picture.imageData ?? "")
  );
}

exports.canEditPicture = canEditPicture;
exports.canProcessPictureRaster = canProcessPictureRaster;
