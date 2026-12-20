import { documentMimeType, fileCommandDetail } from 'ooxml-core/embedding';
import { xlsxSaveExtension } from 'ooxml-core/xlsx';

// src/xlsx/events.ts
var XLSX_EDITOR_EVENTS = [
  "workbook-change",
  "workbook-load",
  "workbook-error",
  "workbook-warning",
  "readonly-change",
  "mode-change",
  "zoom-change",
  "ribbon-action",
  "ribbon-customize",
  "file-command",
  "selection-change",
  "sheet-change",
  "dirty-change",
  "collaboration-change",
  "office-ribbon-add-in",
  "validation-error"
], CANCELABLE = /* @__PURE__ */ new Set(["file-command"]);
function emitEvent(target, type, detail) {
  return typeof CustomEvent > "u" ? true : target.dispatchEvent(
    new CustomEvent(type, {
      detail,
      bubbles: true,
      composed: true,
      cancelable: CANCELABLE.has(type)
    })
  );
}
function emit(target, type, detail) {
  return emitEvent(target, type, detail);
}
var XLSX_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", ODS_TYPE = "application/vnd.oasis.opendocument.spreadsheet", TYPES = {
  xlsx: XLSX_TYPE,
  xlsm: documentMimeType(".xlsm"),
  xlam: documentMimeType(".xlam"),
  xltx: documentMimeType(".xltx"),
  xltm: documentMimeType(".xltm"),
  csv: "text/csv;charset=utf-8",
  xls: documentMimeType(".xls"),
  xla: documentMimeType(".xla"),
  xlsb: documentMimeType(".xlsb"),
  ods: ODS_TYPE,
  fods: "application/vnd.oasis.opendocument.spreadsheet-flat-xml"
}, OPEN_ACCEPT = ".xlsx,.xlsm,.xltx,.xltm,.xlam,.xlsb,.xls,.xla,.ods,.fods,.csv,.tsv,.txt";
function announceFileCommand(host, command, fileName) {
  return emit(host, "file-command", fileCommandDetail(command, fileName));
}
var extensionOf = (fileName) => /\.([^./\\]+)$/.exec(fileName)?.[1]?.toLowerCase() ?? "";
function binaryCopyExtension(fileName, workbook) {
  if (workbook?.format === "xlsb") return "xlsb";
  if (workbook?.format === "xls")
    return workbook.legacyAddin ?? extensionOf(fileName) === "xla" ? "xla" : "xls";
}
function withExtension(fileName, extension) {
  return `${fileName.trim().replace(/\.[^./\\]+$/, "") || "Book1"}.${extension}`;
}
function saveExtension(fileName, workbook, packageKind) {
  let extension = extensionOf(fileName);
  return (extension === "ods" || extension === "fods") && !needsExcelPackage(workbook) ? "ods" : workbook ? xlsxSaveExtension(workbook, packageKind ? { packageKind } : {}) : "xlsx";
}
function needsExcelPackage(workbook) {
  return workbook?.format === "xlam" || workbook?.format === "xls" && !!workbook.legacyAddin || // Imported Basic libraries require a separate ODS copy. They do
  // not require an Excel file, which would discard the libraries.
  !!workbook?.requiresMacroCopy && workbook.format !== "ods" || !!workbook?.hasCustomRibbon || !!workbook?.vba?.hasProject || !!workbook?.vba?.macroSheets || !!workbook?.vba?.suspicious;
}
var activeFormats = /* @__PURE__ */ new WeakMap();
function rememberSaveFormat(workbook, format) {
  activeFormats.set(workbook, format);
}
function currentExtension(fileName, workbook) {
  if (!workbook) return saveExtension(fileName, void 0);
  let format = activeFormats.get(workbook) ?? openedFormat(workbook);
  return format === "new" ? saveExtension(fileName, workbook) : format === "ods" && !needsExcelPackage(workbook) ? "ods" : saveExtension("", workbook);
}
var openedFormats = /* @__PURE__ */ new WeakMap(), openedFormat = (workbook) => openedFormats.get(workbook) ?? workbook.format;
function keepSaveFormat(from, to) {
  let opened = openedFormat(from), active = activeFormats.get(from);
  ["new", "ods", "csv", "xls", "xlsb"].includes(opened) && openedFormats.set(to, opened), active && activeFormats.set(to, active), to.warnings = [.../* @__PURE__ */ new Set([...from.warnings, ...to.warnings])];
}
function changePackageFormat(workbook, format) {
  openedFormats.delete(workbook), workbook.format = format;
}
function convertedSource(workbook) {
  let format = openedFormat(workbook);
  return !activeFormats.has(workbook) && (format === "xlsb" || format === "xls" || format === "csv");
}
function requiresConversionCopy(workbook) {
  return !!workbook && (convertedSource(workbook) || (activeFormats.get(workbook) ?? openedFormat(workbook)) === "ods");
}
var workbookMime = (fileName) => TYPES[extensionOf(fileName)] ?? XLSX_TYPE;
function blobFor(bytes, fileName) {
  return new Blob([new Uint8Array(bytes)], { type: workbookMime(fileName) });
}
function downloadBytes(doc, bytes, fileName, mime) {
  if (typeof URL.createObjectURL != "function")
    throw new Error("This browser cannot start the download. The workbook is still open.");
  let url = URL.createObjectURL(
    mime ? new Blob([new Uint8Array(bytes)], { type: mime }) : blobFor(bytes, fileName)
  ), anchor = doc.createElement("a");
  anchor.href = url, anchor.download = fileName, anchor.style.display = "none", doc.body.append(anchor);
  try {
    anchor.click();
  } finally {
    anchor.remove(), setTimeout(() => URL.revokeObjectURL(url), 1e3);
  }
}
function pickFile(root, accept = OPEN_ACCEPT) {
  let input = (root.ownerDocument ?? document).createElement("input");
  return input.type = "file", input.accept = accept, input.hidden = true, root.append(input), new Promise((resolve, reject) => {
    input.addEventListener("change", () => {
      let file = input.files?.[0];
      if (input.remove(), !file) return resolve(void 0);
      file.arrayBuffer().then((buffer) => resolve({ bytes: new Uint8Array(buffer), name: file.name }), reject);
    }), input.addEventListener("cancel", () => {
      input.remove(), resolve(void 0);
    }), input.click();
  });
}

export { XLSX_EDITOR_EVENTS, announceFileCommand, binaryCopyExtension, blobFor, changePackageFormat, convertedSource, currentExtension, downloadBytes, emit, emitEvent, extensionOf, keepSaveFormat, needsExcelPackage, openedFormat, pickFile, rememberSaveFormat, requiresConversionCopy, saveExtension, withExtension, workbookMime };
