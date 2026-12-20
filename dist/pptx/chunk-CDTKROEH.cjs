'use strict';

var opc = require('ooxml-core/opc');

// src/pptx/render/hyperlink-security.ts
var PPTX_HYPERLINK_POLICY = { additionalOpenSchemes: ["tel"], openRelative: false };
function setOpenRelativeHyperlinks(enabled) {
  PPTX_HYPERLINK_POLICY.openRelative = enabled;
}
function isUrlSafe(url) {
  return isPpactionUrl(url) || opc.isStorableHyperlinkHref(url, PPTX_HYPERLINK_POLICY);
}
function safeOpenUrl(url) {
  if (isPpactionUrl(url) || !opc.isOpenableHyperlinkHref(url, PPTX_HYPERLINK_POLICY)) {
    if (typeof console !== "undefined") {
      console.warn(`[pptx-viewer] Blocked attempt to open unsafe URL: ${url.slice(0, 100)}`);
    }
    return false;
  }
  if (typeof window === "undefined") {
    return false;
  }
  window.open(url, "_blank", "noopener,noreferrer");
  return true;
}
function clampSlideIndex(index, totalSlides) {
  if (totalSlides <= 0) {
    return null;
  }
  if (!Number.isFinite(index)) {
    return null;
  }
  return Math.max(0, Math.min(totalSlides - 1, Math.floor(index)));
}
function resolveSlideJump(actionType, currentSlideIndex, totalSlides, targetSlideIndex) {
  switch (actionType) {
    case "slide":
      if (typeof targetSlideIndex === "number") {
        return clampSlideIndex(targetSlideIndex, totalSlides);
      }
      return null;
    case "firstSlide":
      return 0;
    case "lastSlide":
      return totalSlides > 0 ? totalSlides - 1 : null;
    case "nextSlide":
      return clampSlideIndex(currentSlideIndex + 1, totalSlides);
    case "prevSlide":
      return clampSlideIndex(currentSlideIndex - 1, totalSlides);
    case "endShow":
      return "endShow";
    case "none":
    case "url":
    default:
      return null;
  }
}
function isPpactionUrl(url) {
  if (!url || typeof url !== "string") {
    return false;
  }
  return url.toLowerCase().startsWith("ppaction://");
}
function resolveHyperlinkHref(url) {
  if (!url || isPpactionUrl(url) || !opc.isOpenableHyperlinkHref(url, PPTX_HYPERLINK_POLICY)) {
    return void 0;
  }
  return url.trim();
}
function parsePpactionUrl(url) {
  if (!isPpactionUrl(url)) {
    return null;
  }
  let targetSlideIndex;
  const qIndex = url.indexOf("?");
  if (qIndex >= 0) {
    const queryStr = url.slice(qIndex + 1);
    const params = new URLSearchParams(queryStr);
    const slideIndexStr = params.get("slideIndex");
    if (slideIndexStr !== null) {
      const parsed = parseInt(slideIndexStr, 10);
      if (Number.isFinite(parsed)) {
        targetSlideIndex = parsed;
      }
    }
    params.delete("slideIndex");
    const remaining = params.toString();
    const action = remaining ? `${url.slice(0, qIndex)}?${remaining}` : url.slice(0, qIndex);
    return { action, targetSlideIndex };
  }
  return { action: url, targetSlideIndex };
}

exports.clampSlideIndex = clampSlideIndex;
exports.isPpactionUrl = isPpactionUrl;
exports.isUrlSafe = isUrlSafe;
exports.parsePpactionUrl = parsePpactionUrl;
exports.resolveHyperlinkHref = resolveHyperlinkHref;
exports.resolveSlideJump = resolveSlideJump;
exports.safeOpenUrl = safeOpenUrl;
exports.setOpenRelativeHyperlinks = setOpenRelativeHyperlinks;
