'use strict';

var addIns = require('ooxml-core/automation/add-ins');

// src/ribbon/add-in-manifest-file.ts
async function readAddInInput(input, options) {
  let bytes;
  if (input instanceof File) {
    const limit = /\.zip$/i.test(input.name) ? addIns.PACKAGE_BYTES : addIns.MANIFEST_BYTES;
    if (input.size > limit) throw new addIns.AddInManifestError("limit");
    bytes = new Uint8Array(await input.arrayBuffer());
  } else {
    if (input.byteLength > addIns.PACKAGE_BYTES) throw new addIns.AddInManifestError("limit");
    bytes = new Uint8Array(input);
    if (input instanceof ArrayBuffer) bytes = bytes.slice();
  }
  return { bytes, addIn: await addIns.readLocalAddIn(bytes, options) };
}
function addInError(error) {
  return error instanceof addIns.AddInManifestError ? {
    manifest: "The add-in manifest is invalid.",
    package: "The add-in package is invalid or missing a file.",
    limit: "The add-in file exceeds the size or entry limit.",
    url: "The add-in specifies an unsafe URL or origin.",
    host: "The add-in does not support this editor.",
    version: "This manifest version is unsupported.",
    content: "Content add-ins are unavailable in this editor.",
    extension: "This add-in type is unsupported."
  }[error.code] : "Could not update the add-in.";
}

Object.defineProperty(exports, "readLocalAddIn", {
  enumerable: true,
  get: function () { return addIns.readLocalAddIn; }
});
exports.addInError = addInError;
exports.readAddInInput = readAddInInput;
