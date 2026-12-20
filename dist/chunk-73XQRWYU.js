import { protectedExtension } from './chunk-LLGB4QNL.js';
import { emit } from './chunk-KGFONXPF.js';
import { fileCommandDetail, documentMimeType } from 'ooxml-core/embedding';

function openMergedDocument(host, bytes, fileName) {
  openGeneratedDocument(host, bytes, fileName, "openMergedDocument");
}
function openGeneratedDocument(host, bytes, fileName, command) {
  emit(host, "file-command", { command, fileName, bytes }, { cancelable: true }) && downloadBytes(bytes, fileName);
}
function announceFileCommand(host, command, fileName) {
  return emit(host, "file-command", fileCommandDetail(command, fileName), { cancelable: true });
}
function wordBlob(bytes, fileName) {
  let type = /\.pdf$/i.test(fileName) ? "application/pdf" : /\.thmx$/i.test(fileName) ? "application/vnd.ms-officetheme" : documentMimeType(/\.do[ct][xm]?$/i.test(fileName) ? fileName : "Document.docx");
  return new Blob([new Uint8Array(bytes)], { type });
}
function downloadBytes(bytes, fileName) {
  let url = URL.createObjectURL(wordBlob(bytes, fileName)), anchor = document.createElement("a");
  anchor.href = url, anchor.download = fileName, anchor.style.display = "none", document.body.append(anchor), anchor.click(), anchor.remove(), setTimeout(() => URL.revokeObjectURL(url), 1e3);
}
function downloadText(text, fileName) {
  let url = URL.createObjectURL(new Blob([text], { type: "text/plain;charset=utf-8" })), anchor = document.createElement("a");
  anchor.href = url, anchor.download = fileName, anchor.style.display = "none", document.body.append(anchor), anchor.click(), anchor.remove(), setTimeout(() => URL.revokeObjectURL(url), 1e3);
}
function isPdfBytes(bytes) {
  return String.fromCharCode(...bytes.subarray(0, 1024)).includes("%PDF-");
}
function withExtension(fileName, extension) {
  return `${fileName.replace(/\.[^./\\]+$/, "") || "Document"}.${extension}`;
}
function wordOutputExtension(template, macros) {
  return template ? macros ? "dotm" : "dotx" : macros ? "docm" : "docx";
}
function docxFileName(fileName) {
  return /\.(doc|rtf|odt|ott|fodt|pdf)$/i.test(fileName) ? withExtension(fileName, "docx") : fileName;
}
function wordCopyName(target, source) {
  return target.toLowerCase() === source.toLowerCase() ? target.replace(/(\.[^./\\]+)$/, "-copy$1") : target;
}
async function savedWordFileName(fileName, bytes) {
  let name = docxFileName(fileName), protectedFormat = protectedExtension(bytes);
  if (protectedFormat) return withExtension(name, protectedFormat);
  try {
    let { officePackageExtension } = await import('ooxml-core/opc/vba'), extension = await officePackageExtension(bytes);
    if (extension && /^do[ct][xm]$/.test(extension)) return withExtension(name, extension);
  } catch {
  }
  return name;
}

export { announceFileCommand, docxFileName, downloadBytes, downloadText, isPdfBytes, openGeneratedDocument, openMergedDocument, savedWordFileName, withExtension, wordBlob, wordCopyName, wordOutputExtension };
