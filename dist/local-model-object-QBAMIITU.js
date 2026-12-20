import { createInsertDialogFrame } from './chunk-ZO4V4SWP.js';
import './chunk-4INH5I6K.js';
import './chunk-DHWAV7LQ.js';
import './chunk-CNLG6MPB.js';
import './chunk-LC3J4FK3.js';
import './chunk-5M7LW5LN.js';
import './chunk-BLDJNF5J.js';
import { withTokens } from './chunk-RC3W3CDI.js';
import './chunk-O2P4IQXC.js';
import { isSelfContainedGlb, GLB_MIME } from 'ooxml-core/drawingml';
import { MAX_LOCAL_OBJECT_BYTES, readEmbeddableOfficePackage } from 'ooxml-core/opc';

// raw-css:src/form/local-model-object.css?raw
var local_model_object_default = `.office-local-object-picker {
	display: grid;
	min-inline-size: 0;
	justify-items: start;
	gap: var(--office-space-2);
	font: var(--office-font-size) / var(--office-line-height) var(--office-font);
	color: var(--office-foreground);
}

.office-local-object-picker > button {
	box-sizing: border-box;
	max-inline-size: 100%;
	min-block-size: var(--office-control-height-lg);
	padding: var(--office-space-1-5) var(--office-space-3-5);
	border: var(--office-border-width) solid var(--office-control-border);
	border-radius: var(--office-radius-md);
	background: var(--office-surface);
	color: var(--office-foreground);
	font: inherit;
	font-weight: var(--office-font-weight-medium);
	overflow-wrap: anywhere;
	cursor: pointer;
	touch-action: manipulation;
}

.office-local-object-picker > button:hover:not(:disabled) {
	background: var(--office-selected);
}

.office-local-object-picker > button:focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: var(--office-focus-offset);
}

.office-local-object-picker > button:disabled {
	opacity: 0.55;
	cursor: not-allowed;
}

.office-local-object-picker > p {
	margin: 0;
	color: var(--office-muted-foreground);
}

.office-local-object-picker > [role='status'] {
	min-inline-size: 0;
	max-inline-size: 100%;
	overflow-wrap: anywhere;
}

.office-local-object-picker > [role='alert'] {
	color: var(--office-danger);
	overflow-wrap: anywhere;
}

.office-local-object-picker > :is([role='status'], [role='alert']):empty {
	position: absolute;
}

@media (pointer: coarse), (max-width: 767px) {
	.office-local-object-picker > button {
		min-block-size: var(--office-target-size-touch);
	}
}

@media (forced-colors: active) {
	.office-local-object-picker > button {
		border-color: ButtonText;
		background: ButtonFace;
		color: ButtonText;
	}

	.office-local-object-picker > button:focus-visible {
		outline-color: Highlight;
	}
}
`;

// src/form/local-model-object.ts
var filePickerStyles = withTokens(local_model_object_default);
function pickLocalModelObject(host, kind, labels, maxBytes = MAX_LOCAL_OBJECT_BYTES) {
  let doc = host.ownerDocument, body = doc.createElement("div");
  body.className = "office-local-object-picker";
  let style = doc.createElement("style");
  style.textContent = filePickerStyles;
  let browse = doc.createElement("button");
  browse.type = "button", browse.textContent = labels.browse;
  let input = doc.createElement("input");
  input.type = "file", input.hidden = true, input.setAttribute("aria-label", labels.browse), input.accept = kind === "model3d" ? ".glb" : ".docx,.xlsx,.pptx", browse.addEventListener("click", () => input.click());
  let types = doc.createElement("p");
  types.textContent = kind === "model3d" ? "GLB" : "DOCX, XLSX, PPTX";
  let filename = doc.createElement("div");
  filename.setAttribute("role", "status");
  let status = doc.createElement("div");
  return status.setAttribute("role", "alert"), body.append(style, browse, input, types, filename, status), new Promise((resolve) => {
    let busy = false, frame = createInsertDialogFrame(
      host,
      body,
      () => {
        insert();
      },
      () => {
        resolve(void 0), frame.dialog.remove();
      }
    );
    function sync() {
      browse.disabled = busy, frame.sync(
        labels.heading,
        labels.close,
        labels.cancel,
        labels.insert,
        !busy && !!input.files?.length
      );
    }
    async function insert() {
      let file = input.files?.[0];
      if (!(!file || busy)) {
        busy = true, status.textContent = "", sync();
        try {
          if (file.size > maxBytes) throw new Error(labels.error);
          let item = await localObject(doc, file, kind);
          frame.dialog.open && frame.dialog.isConnected && (resolve(item), frame.dialog.close());
        } catch {
          status.textContent = labels.error;
        } finally {
          busy = false, sync(), frame.dialog.isConnected || resolve(void 0);
        }
      }
    }
    input.addEventListener("change", () => {
      filename.textContent = input.files?.[0]?.name ?? "", status.textContent = "", sync();
    }), sync(), frame.dialog.show();
  });
}
async function localObject(doc, file, kind) {
  if (file.size < 1 || file.size > MAX_LOCAL_OBJECT_BYTES) throw new Error("Invalid file size");
  let extension = file.name.split(".").pop()?.toLowerCase() ?? "", bytes = await file.arrayBuffer();
  if (kind === "model3d") {
    if (extension !== "glb" || !isSelfContainedGlb(new Uint8Array(bytes)))
      throw new Error("Expected a self-contained GLB 2.0 model");
    return { kind, name: file.name, bytes, mime: GLB_MIME, preview: iconPreview(doc, "GLB") };
  }
  let format = await readEmbeddableOfficePackage(bytes, extension);
  return {
    kind,
    name: file.name,
    bytes,
    format,
    preview: iconPreview(doc, format.extension.toUpperCase())
  };
}
function localObjectIconBytes(item) {
  let png = atob(item.preview.slice(22));
  return Uint8Array.from(png, (letter) => letter.charCodeAt(0));
}
function iconPreview(doc, extension) {
  let canvas = doc.createElement("canvas");
  canvas.width = 160, canvas.height = 160;
  let ctx = canvas.getContext("2d");
  if (!ctx) throw new Error("Could not render object preview");
  return ctx.fillStyle = "#f1f5f9", ctx.fillRect(18, 12, 124, 136), ctx.strokeStyle = "#334155", ctx.lineWidth = 3, ctx.strokeRect(18, 12, 124, 136), ctx.fillStyle = "#334155", ctx.font = "bold 24px sans-serif", ctx.textAlign = "center", ctx.fillText(extension, 80, 88, 110), canvas.toDataURL("image/png");
}

export { localObjectIconBytes, pickLocalModelObject };
