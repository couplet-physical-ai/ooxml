'use strict';

var chunkPHTS4U7F_cjs = require('./chunk-PHTS4U7F.cjs');
require('./chunk-GSZCPUCF.cjs');
var chunkNNFAQU2C_cjs = require('./chunk-NNFAQU2C.cjs');
var chunkGLPYTOQG_cjs = require('./chunk-GLPYTOQG.cjs');
require('./chunk-H2E3V352.cjs');
require('./chunk-AATKGZ5D.cjs');
require('./chunk-RJOR6XNG.cjs');
require('./chunk-RC3VAESC.cjs');
require('./chunk-XENKDXY6.cjs');
require('./chunk-YKQC6SDC.cjs');
require('./chunk-POUQZENC.cjs');
require('./chunk-TZF262D7.cjs');
var chunkJLG4BMIR_cjs = require('./chunk-JLG4BMIR.cjs');
require('./chunk-3CBZLIWH.cjs');
var pptx = require('ooxml-core/pptx');

var limit = (value) => Math.max(0, Math.min(1, value));
function removePictureBackground(context) {
  const { host, text, picture, signal } = context;
  const doc = host.ownerDocument;
  const pictureArea = doc.createElement("button");
  pictureArea.type = "button";
  pictureArea.style.cssText = "position:relative;display:block;max-width:100%;width:max-content;padding:0;border:0;touch-action:none;cursor:crosshair;background:var(--office-surface-muted, #dfdfdf)";
  pictureArea.setAttribute(
    "aria-label",
    text("pptx.pictureFormat.picturePreview", "Picture preview")
  );
  pictureArea.hidden = true;
  const image = doc.createElement("img");
  image.alt = "";
  image.draggable = false;
  image.style.cssText = "display:block;max-width:min(100%, calc(100vw - 80px));max-height:55vh";
  const marquee = doc.createElement("span");
  marquee.dataset.pptxRemovalMarquee = "";
  marquee.setAttribute("aria-hidden", "true");
  marquee.style.cssText = "position:absolute;border:1px dashed var(--office-ring,#0078d4);pointer-events:none";
  const cursor = doc.createElement("span");
  cursor.style.cssText = "position:absolute;width:12px;height:12px;border:2px solid white;outline:1px solid black;border-radius:50%;transform:translate(-50%,-50%);pointer-events:none";
  cursor.hidden = true;
  pictureArea.append(image, marquee, cursor);
  const marks = {
    foreground: (picture.imageEffects?.backgroundRemoval?.foregroundMarks ?? []).slice(
      0,
      chunkJLG4BMIR_cjs.MAX_PICTURE_MARKS
    ),
    background: (picture.imageEffects?.backgroundRemoval?.backgroundMarks ?? []).slice(
      0,
      chunkJLG4BMIR_cjs.MAX_PICTURE_MARKS
    )
  };
  let mode = "foreground";
  let point = [0.5, 0.5];
  let start;
  let url;
  let busy = true;
  let worker;
  let original;
  const options = doc.createElement("div");
  options.style.cssText = "display:flex;gap:8px;flex-wrap:wrap";
  const foreground = doc.createElement("button");
  const background = doc.createElement("button");
  foreground.type = background.type = "button";
  foreground.textContent = text("pptx.pictureFormat.markKeep", "Mark Areas to Keep");
  background.textContent = text("pptx.pictureFormat.markRemove", "Mark Areas to Remove");
  options.append(foreground, background);
  const choose = (value) => {
    mode = value;
    foreground.setAttribute("aria-pressed", String(value === "foreground"));
    background.setAttribute("aria-pressed", String(value === "background"));
  };
  choose(mode);
  foreground.addEventListener("click", () => choose("foreground"));
  background.addEventListener("click", () => choose("background"));
  const dialog = chunkPHTS4U7F_cjs.pictureDialog(
    context,
    text("pptx.pictureFormat.removeBackground", "Remove Background"),
    () => {
      if (!busy) void render(false).catch(dialog.fail);
    },
    {
      apply: text("pptx.pictureFormat.keepChanges", "Keep Changes"),
      cancel: text("pptx.pictureFormat.discard", "Discard")
    }
  );
  const help = doc.createElement("p");
  help.id = "pptx-picture-mark-instructions";
  help.textContent = text(
    "pptx.pictureFormat.markInstructions",
    "Drag to mark an area, or move with arrow keys and press Space to mark a point."
  );
  pictureArea.setAttribute("aria-describedby", help.id);
  dialog.body.prepend(options, help, pictureArea);
  function mark(from, to) {
    if (busy) return;
    if (marks.foreground.length + marks.background.length >= chunkJLG4BMIR_cjs.MAX_PICTURE_MARKS) {
      dialog.status.textContent = text(
        "pptx.pictureFormat.markLimit",
        "The picture has reached the mark limit."
      );
      return;
    }
    const stroke = { x1: from[0], y1: from[1], x2: to[0], y2: to[1] };
    marks[mode].push(stroke);
    void render(true).catch(dialog.fail);
  }
  function pointer(event) {
    const bounds = pictureArea.getBoundingClientRect();
    return [
      limit((event.clientX - bounds.left) / bounds.width),
      limit((event.clientY - bounds.top) / bounds.height)
    ];
  }
  pictureArea.addEventListener("pointerdown", (event) => {
    if (!busy && event.isPrimary && event.button === 0) {
      start = pointer(event);
      pictureArea.setPointerCapture(event.pointerId);
    }
  });
  pictureArea.addEventListener("pointerup", (event) => {
    if (start) mark(start, pointer(event));
    start = void 0;
  });
  pictureArea.addEventListener("pointercancel", () => {
    start = void 0;
  });
  pictureArea.addEventListener("focus", () => moveCursor(point));
  pictureArea.addEventListener("blur", () => {
    cursor.hidden = true;
  });
  pictureArea.addEventListener("keydown", (event) => {
    const step = event.shiftKey ? 0.1 : 0.02;
    switch (event.key) {
      case "ArrowLeft":
        moveCursor([point[0] - step, point[1]]);
        break;
      case "ArrowRight":
        moveCursor([point[0] + step, point[1]]);
        break;
      case "ArrowUp":
        moveCursor([point[0], point[1] - step]);
        break;
      case "ArrowDown":
        moveCursor([point[0], point[1] + step]);
        break;
      case " ":
      case "Enter":
        mark(point, point);
        break;
      default:
        return;
    }
    event.preventDefault();
  });
  function moveCursor(next) {
    point = [limit(next[0]), limit(next[1])];
    cursor.style.left = `${point[0] * 100}%`;
    cursor.style.top = `${point[1] * 100}%`;
    cursor.hidden = false;
  }
  signal.addEventListener(
    "abort",
    () => {
      worker?.close();
      if (url) URL.revokeObjectURL(url);
    },
    { once: true }
  );
  dialog.show();
  dialog.status.textContent = text("pptx.pictureFormat.processing", "Processing picture\u2026");
  void (async () => {
    const blob = await chunkPHTS4U7F_cjs.pictureSource(
      context,
      picture,
      Boolean(picture.imageEffects?.backgroundRemoval)
    );
    signal.throwIfAborted();
    worker = chunkGLPYTOQG_cjs.createPictureWorker(signal);
    original = (await worker.open(blob)).source;
    await render(true);
  })().catch(dialog.fail);
  async function render(preview) {
    if (!worker) return;
    busy = true;
    dialog.sync(false);
    const result = await worker.send({ kind: "remove", marks, preview });
    signal.throwIfAborted();
    if (result.kind !== "removed") throw new Error("Background removal failed");
    if (preview) {
      if (url) URL.revokeObjectURL(url);
      url = URL.createObjectURL(result.image);
      image.src = url;
      const descriptor = chunkNNFAQU2C_cjs.getImageBackgroundRemoval({
        ...picture,
        imageEffects: { backgroundRemoval: result.removal }
      });
      if (descriptor) {
        const { top, right, bottom, left } = descriptor.retained;
        marquee.style.inset = `${top * 100}% ${(1 - right) * 100}% ${(1 - bottom) * 100}% ${left * 100}%`;
      }
      pictureArea.hidden = false;
      dialog.status.textContent = "";
      busy = false;
      dialog.sync(true);
    } else {
      const [data, source] = await Promise.all([
        chunkGLPYTOQG_cjs.pictureDataUrl(result.image),
        chunkGLPYTOQG_cjs.pictureDataUrl(original)
      ]);
      if (chunkPHTS4U7F_cjs.commitPicture(context, pptx.removePictureBackgroundPatch(picture, data, source, result.removal)))
        dialog.close();
      else dialog.fail();
    }
  }
}

exports.removePictureBackground = removePictureBackground;
