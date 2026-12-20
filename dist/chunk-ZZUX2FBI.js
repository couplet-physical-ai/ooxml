import { normalizeEditorLocale } from './chunk-Z7YCQDRB.js';
import { normalizeThemeMode } from 'ooxml-core/docx/ui';

var DOCX_EDITOR_ATTRIBUTES = [
  "locale",
  "read-only",
  "file-name",
  "review-author",
  "review-display",
  "theme",
  "show-thumbnails",
  "show-toolbar"
], DEFAULT_FILE_NAME = "Document1.docx", DEFAULT_REVIEW_AUTHOR = "Author";
function normalizeReviewDisplay(value) {
  return value === "simple" || value === "final" || value === "original" ? value : "all";
}
function modifiedStamp(reviewAuthor) {
  return reviewAuthor && reviewAuthor !== DEFAULT_REVIEW_AUTHOR ? { author: reviewAuthor } : {};
}
function isDocxEditorAttribute(name) {
  return DOCX_EDITOR_ATTRIBUTES.includes(name);
}
function applyAttribute(target, name, value) {
  if (name === "locale")
    normalizeEditorLocale(value ?? "en") !== target.locale && (target.locale = value ?? "en");
  else if (name === "read-only")
    target.readOnly = value !== null;
  else if (name === "file-name") {
    let next = value ?? DEFAULT_FILE_NAME;
    next !== target.fileName && (target.fileName = next);
  } else if (name === "theme") {
    let next = normalizeThemeMode(value);
    next !== target.theme && (target.theme = next);
  } else if (name === "show-thumbnails") {
    let next = value !== null && value !== "false";
    next !== target.showThumbnails && (target.showThumbnails = next);
  } else if (name === "show-toolbar") {
    let next = value !== "false";
    next !== target.showToolbar && (target.showToolbar = next);
  } else if (name === "review-display") {
    let next = normalizeReviewDisplay(value);
    next !== target.reviewDisplay && (target.reviewDisplay = next);
  } else {
    let next = value || DEFAULT_REVIEW_AUTHOR;
    next !== target.reviewAuthor && (target.reviewAuthor = next);
  }
}
function reflectAttribute(element, name, value) {
  if (typeof element.setAttribute != "function") return;
  if (name === "show-toolbar" && typeof value == "boolean") {
    element.getAttribute(name) !== (value ? null : "false") && (value ? element.removeAttribute(name) : element.setAttribute(name, "false"));
    return;
  }
  if (typeof value == "boolean") {
    element.hasAttribute(name) !== value && element.toggleAttribute(name, value);
    return;
  }
  let current = element.getAttribute(name);
  current !== value && (name === "review-display" && current === null && value === "all" || name === "locale" && current !== null && normalizeEditorLocale(current) === value || element.setAttribute(name, value));
}

export { DEFAULT_FILE_NAME, DEFAULT_REVIEW_AUTHOR, DOCX_EDITOR_ATTRIBUTES, applyAttribute, isDocxEditorAttribute, modifiedStamp, normalizeReviewDisplay, reflectAttribute };
