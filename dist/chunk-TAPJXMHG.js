import { renderPage } from './chunk-C5DN3TI4.js';
import { visioMasterDropRefusal, visioMasterDropSize, visioMasterPreviewBox } from 'ooxml-core/visio/ui';
import { visioBuiltInStencil } from 'ooxml-core/visio';

var DOCUMENT_STENCIL_ID = "document", DOCUMENT_STENCIL_NAME = "Document Stencil", DOCUMENT_MASTER_PREFIX = "document:", DOCUMENT_MASTER_LIMIT = 200, EMPTY_SHAPES_DOCUMENT = {
  key: "",
  masters: [],
  docked: [],
  unavailable: [],
  omitted: 0
};
function documentMaster(model, id) {
  if (!id.startsWith(DOCUMENT_MASTER_PREFIX)) return;
  let masterId = id.slice(DOCUMENT_MASTER_PREFIX.length);
  return model?.masters?.find((master) => master.id === masterId);
}
function masterPreview(master) {
  if (!master.shapes.length) return;
  let page = {
    id: `master-${master.id}`,
    name: master.name,
    width: master.width,
    height: master.height,
    isBackground: false,
    shapes: master.shapes,
    connectors: []
  };
  try {
    let { svg } = renderPage({ format: "vsdx", pages: [page], diagnostics: [] }, page, {
      interactive: !1
    });
    for (let node of svg.querySelectorAll("title, text, foreignObject")) node.remove();
    let box = visioMasterPreviewBox(master), side = Math.max(box.width, box.height) * 1.12, x = box.x + box.width / 2 - side / 2, y = master.height - (box.y + box.height / 2) - side / 2;
    return svg.setAttribute("viewBox", `${x} ${y} ${side} ${side}`), svg.removeAttribute("role"), svg.removeAttribute("aria-label"), svg.setAttribute("aria-hidden", "true"), svg.setAttribute("class", "master-preview"), svg;
  } catch {
    return;
  }
}
function shapesDocument(model) {
  let all = model?.masters ?? [], listed = all.slice(0, DOCUMENT_MASTER_LIMIT), docked = [
    ...new Set(
      (model?.stencils ?? []).flatMap((file) => {
        let id = visioBuiltInStencil(file);
        return id ? [id] : [];
      })
    )
  ], unavailable = [
    ...new Set((model?.stencils ?? []).filter((file) => !visioBuiltInStencil(file)))
  ];
  return !listed.length && !docked.length && !unavailable.length ? EMPTY_SHAPES_DOCUMENT : {
    key: JSON.stringify([docked, unavailable, listed.map((master) => [master.id, master.name])]),
    docked,
    unavailable,
    omitted: all.length - listed.length,
    masters: listed.map((master) => {
      let unsupported = visioMasterDropRefusal(master);
      return {
        id: `${DOCUMENT_MASTER_PREFIX}${master.id}`,
        name: master.name,
        // A plain box until the preview is drawn, and when the master has none.
        path: "M4 6h16v12H4Z",
        size: visioMasterDropSize(master),
        draw: () => masterPreview(master),
        ...unsupported ? { unsupported } : {}
      };
    })
  };
}
function unavailableStencil(doc, file, t) {
  let section = doc.createElement("section");
  section.dataset.stencilFile = file, section.dataset.unavailable = "", section.setAttribute("aria-label", file);
  let header = doc.createElement("div");
  header.className = "stencil-header";
  let title = doc.createElement("span");
  title.className = "stencil-title", title.textContent = file, header.append(title);
  let note = doc.createElement("p");
  return note.className = "shapes-empty", note.textContent = t(
    "This stencil file is not available here. Its shapes already used in the drawing are in the Document Stencil."
  ), section.append(header, note), section;
}

// src/visio/stencil-files.ts
var MY_SHAPES_ID = "my-shapes", MY_SHAPES_NAME = "My Shapes", MAX_STENCIL_BYTES = 32 * 1024 * 1024, MAX_OPEN_BYTES = 64 * 1024 * 1024, MAX_OPEN = 16, MAX_LISTED = 500, StencilFileError = class extends Error {
  constructor(fileName, message) {
    super(message);
    this.fileName = fileName;
  }
  fileName;
};
function stencilErrorMessage(error, t) {
  let message = t(error instanceof Error ? error.message : String(error));
  return error instanceof StencilFileError ? `${error.fileName}: ${message}` : message;
}
var StencilFiles = class {
  #open = /* @__PURE__ */ new Map();
  #previous = /* @__PURE__ */ new Map();
  #next = 1;
  get opened() {
    return [...this.#open.values()];
  }
  fileMaster(id) {
    return this.#masters.get(id);
  }
  #masters = /* @__PURE__ */ new Map();
  get(id) {
    return this.#open.get(id);
  }
  close(id) {
    for (let master of this.#open.get(id)?.masters ?? []) this.#masters.delete(master.id);
    this.#open.delete(id), this.#previous.delete(id);
  }
  async open(name, bytes) {
    if (/\.vs[st]$/i.test(name))
      throw new StencilFileError(name, "Legacy binary stencils (.vss, .vst) are not supported.");
    return (await this.#prepare(
      `file-${this.#next++}`,
      name.replace(/\.[^.]*$/, ""),
      bytes,
      /\.vss[xm]$/i.test(name)
    ))();
  }
  canUndo(id) {
    return this.#previous.has(id);
  }
  async apply({
    id,
    name,
    current,
    previous,
    bytes
  }) {
    if (this.get(id) !== current) return false;
    let publish = await this.#prepare(id, name, bytes, true);
    return this.get(id) !== current ? false : (publish(), this.#previous.set(id, previous), true);
  }
  async undo(id) {
    let current = this.get(id), bytes = this.#previous.get(id);
    if (!current || !bytes) return false;
    let publish = await this.#prepare(id, current.name, bytes, current.editable);
    return this.get(id) !== current ? false : (publish(), this.#previous.delete(id), true);
  }
  /** A replacement can be published only after its bounded parse succeeds. */
  async #prepare(id, name, bytes, editable) {
    let checkCapacity = () => {
      let size = bytes.length;
      for (let current of this.#open.values())
        current.id !== id && (size += current.bytes.length);
      if (bytes.length > MAX_STENCIL_BYTES || size > MAX_OPEN_BYTES || this.#open.size >= MAX_OPEN && !this.#open.has(id))
        throw new Error("Close another stencil before opening or editing this one.");
    };
    checkCapacity();
    let { readStencil } = await import('./stencil-client-E7WNTQMK.js'), file = await readStencil(bytes).catch((error) => {
      throw new StencilFileError(name, error instanceof Error ? error.message : String(error));
    });
    if (!editable && !file.masters.length)
      throw new StencilFileError(name, "This file has no shapes.");
    return () => {
      checkCapacity();
      for (let master of this.#open.get(id)?.masters ?? []) this.#masters.delete(master.id);
      let masters = file.masters.slice(0, MAX_LISTED).map((master) => {
        let unsupported = visioMasterDropRefusal(master), listed = {
          id: `file:${id === MY_SHAPES_ID ? id : id.replace("file-", "")}:${master.id}`,
          name: master.name,
          path: "M4 6h16v12H4Z",
          size: visioMasterDropSize(master),
          draw: () => masterPreview(master),
          ...unsupported ? { unsupported } : {}
        };
        return this.#masters.set(listed.id, { bytes, master, listed }), listed;
      }), stencil = { id, name, masters, bytes, editable };
      return this.#open.set(id, stencil), stencil;
    };
  }
}, registries = /* @__PURE__ */ new WeakMap();
function stencilFiles(pane) {
  let files = registries.get(pane);
  return files || registries.set(pane, files = new StencilFiles()), files;
}

export { DOCUMENT_MASTER_LIMIT, DOCUMENT_MASTER_PREFIX, DOCUMENT_STENCIL_ID, DOCUMENT_STENCIL_NAME, EMPTY_SHAPES_DOCUMENT, MAX_STENCIL_BYTES, MY_SHAPES_ID, MY_SHAPES_NAME, StencilFileError, documentMaster, shapesDocument, stencilErrorMessage, stencilFiles, unavailableStencil };
