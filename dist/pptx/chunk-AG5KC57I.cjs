'use strict';

var pptx = require('ooxml-core/pptx');

// src/pptx/render/element-clipboard.ts
var ELEMENT_CLIPBOARD_MIME_TYPE = "application/x-pptx-viewer-elements+json";
var ELEMENT_CLIPBOARD_MARKER = "pptx-viewer/elements";
var ELEMENT_CLIPBOARD_VERSION = 1;
var PASTE_OFFSET_PX = 20;
function generateElementId() {
  return pptx.createEditorId("el");
}
var makeCloneId = pptx.makeStoreAwareId;
function buildElementClipboardPayload(element, isTemplate) {
  return { element: structuredClone(element), isTemplate };
}
function cloneElementForPaste(element, options = {}) {
  const clone = structuredClone(element);
  const intoTemplate = options.intoTemplate ?? false;
  const modelIds = /* @__PURE__ */ new Map();
  const nativeIds = /* @__PURE__ */ new Map();
  const mintId = (node) => {
    const id = makeCloneId(intoTemplate, element.id);
    modelIds.set(node.id, id);
    if (node.shapeId !== void 0) {
      nativeIds.set(node.shapeId, id);
    }
    delete node.shapeId;
    return id;
  };
  clone.id = mintId(clone);
  pptx.reassignDescendantIds(clone, mintId);
  const remapConnections = (node) => {
    if (node.type === "group") {
      node.children.forEach(remapConnections);
    }
    if (node.type !== "connector") {
      return;
    }
    for (const ref of [
      node.shapeStyle?.connectorStartConnection,
      node.shapeStyle?.connectorEndConnection
    ]) {
      if (!ref?.shapeId) {
        continue;
      }
      ref.shapeId = modelIds.get(ref.shapeId) ?? nativeIds.get(ref.shapeId) ?? ref.shapeId;
    }
  };
  remapConnections(clone);
  clone.x += options.offsetX ?? PASTE_OFFSET_PX;
  clone.y += options.offsetY ?? PASTE_OFFSET_PX;
  return clone;
}
function prepareElementsForPaste(data, options = {}) {
  return data.elements.map((element) => cloneElementForPaste(element, options));
}
var BINARY_TAG = "__pptxU8";
function uint8ToBase64(bytes) {
  let binary = "";
  for (let i = 0; i < bytes.length; i++) {
    binary += String.fromCharCode(bytes[i]);
  }
  return btoa(binary);
}
function base64ToUint8(base64) {
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes;
}
function serializeElementClipboard(elements, isTemplate = false) {
  return JSON.stringify(
    {
      marker: ELEMENT_CLIPBOARD_MARKER,
      version: ELEMENT_CLIPBOARD_VERSION,
      isTemplate,
      elements
    },
    (_key, value) => {
      if (value instanceof Uint8Array) {
        return { [BINARY_TAG]: uint8ToBase64(value) };
      }
      return value;
    }
  );
}
function isElementLike(value) {
  if (typeof value !== "object" || value === null) {
    return false;
  }
  const candidate = value;
  return typeof candidate.id === "string" && typeof candidate.type === "string" && typeof candidate.x === "number" && typeof candidate.y === "number" && typeof candidate.width === "number" && typeof candidate.height === "number";
}
function deserializeElementClipboard(text) {
  let parsed;
  try {
    parsed = JSON.parse(text, (_key, value) => {
      if (typeof value === "object" && value !== null) {
        const tagged = value[BINARY_TAG];
        if (typeof tagged === "string") {
          return base64ToUint8(tagged);
        }
      }
      return value;
    });
  } catch {
    return null;
  }
  if (typeof parsed !== "object" || parsed === null) {
    return null;
  }
  const candidate = parsed;
  if (candidate.marker !== ELEMENT_CLIPBOARD_MARKER || candidate.version !== ELEMENT_CLIPBOARD_VERSION || !Array.isArray(candidate.elements) || candidate.elements.length === 0 || !candidate.elements.every(isElementLike)) {
    return null;
  }
  return {
    elements: candidate.elements,
    isTemplate: candidate.isTemplate === true
  };
}

Object.defineProperty(exports, "reassignDescendantIds", {
  enumerable: true,
  get: function () { return pptx.reassignDescendantIds; }
});
exports.ELEMENT_CLIPBOARD_MARKER = ELEMENT_CLIPBOARD_MARKER;
exports.ELEMENT_CLIPBOARD_MIME_TYPE = ELEMENT_CLIPBOARD_MIME_TYPE;
exports.ELEMENT_CLIPBOARD_VERSION = ELEMENT_CLIPBOARD_VERSION;
exports.PASTE_OFFSET_PX = PASTE_OFFSET_PX;
exports.buildElementClipboardPayload = buildElementClipboardPayload;
exports.cloneElementForPaste = cloneElementForPaste;
exports.deserializeElementClipboard = deserializeElementClipboard;
exports.generateElementId = generateElementId;
exports.makeCloneId = makeCloneId;
exports.prepareElementsForPaste = prepareElementsForPaste;
exports.serializeElementClipboard = serializeElementClipboard;
