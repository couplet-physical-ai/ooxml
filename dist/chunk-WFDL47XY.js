import { createInsertDialogFrame } from './chunk-ZO4V4SWP.js';
import { captureDisplayFrame } from './chunk-4KOXU7WR.js';

// src/form/display-clipping.ts
async function captureScreenshot(host, clipping) {
  let image = await captureDisplayFrame(host.ownerDocument);
  if (!(!image || !host.isConnected))
    return clipping ? pickClipping(host, image, clipping) : image;
}
async function captureScreenshotFile(host, name, clipping) {
  let screenshot = await captureScreenshot(host, clipping);
  if (!screenshot) return;
  let blob = await new Promise((resolve) => screenshot.toBlob(resolve, "image/png"));
  return blob ? new File([blob], name + ".png", { type: "image/png" }) : void 0;
}
function pickClipping(host, image, labels) {
  return new Promise((resolve) => {
    let selected, picker = createDisplayRegionPicker(image, labels, (region) => {
      selected = region, sync();
    }), doc = host.ownerDocument, frame = createInsertDialogFrame(
      host,
      picker.element,
      () => {
        if (!selected) return;
        let { x, y, width, height } = selected, crop = doc.createElement("canvas");
        crop.width = width, crop.height = height;
        let output = crop.getContext("2d");
        output?.drawImage(image, x, y, width, height, 0, 0, width, height), resolve(output ? crop : void 0), frame.dialog.close();
      },
      () => {
        resolve(void 0), frame.dialog.remove();
      }
    );
    function sync() {
      frame.sync(labels.heading, labels.close, labels.cancel, labels.insert, !!selected);
    }
    picker.update(), frame.dialog.show();
  });
}
function createDisplayRegionPicker(image, labels, onChange, minimum = 1) {
  let doc = image.ownerDocument, body = doc.createElement("div"), preview = doc.createElement("canvas");
  preview.width = image.width, preview.height = image.height, preview.style.cssText = "display:block;width:100%;height:auto;touch-action:none;cursor:crosshair", preview.setAttribute("aria-label", labels.heading);
  let context = preview.getContext("2d");
  if (!context) throw new Error("Could not render screen preview");
  let fields = doc.createElement("div");
  fields.style.cssText = "display:flex;flex-wrap:wrap;gap:8px;margin-block:8px";
  function field(label, initial, min, max) {
    let caption = doc.createElement("label"), control = doc.createElement("input");
    return control.type = "number", control.required = true, control.value = String(initial), control.min = String(min), control.max = String(max), control.style.width = "8ch", caption.append(label, " ", control), fields.append(caption), control;
  }
  let x = field(labels.x, 0, 0, image.width - 1), y = field(labels.y, 0, 0, image.height - 1), width = field(labels.width, image.width, Math.min(minimum, image.width), image.width), height = field(labels.height, image.height, Math.min(minimum, image.height), image.height), inputs = [x, y, width, height];
  body.append(preview, fields);
  let sync = () => {
    let box = {
      x: x.valueAsNumber,
      y: y.valueAsNumber,
      width: width.valueAsNumber,
      height: height.valueAsNumber
    };
    context.drawImage(image, 0, 0);
    let valid = inputs.every((input) => input.validity.valid) && box.x + box.width <= image.width && box.y + box.height <= image.height;
    valid && (box.width !== image.width || box.height !== image.height) && (context.fillStyle = "rgba(0,0,0,.55)", context.fillRect(0, 0, image.width, image.height), context.drawImage(
      image,
      box.x,
      box.y,
      box.width,
      box.height,
      box.x,
      box.y,
      box.width,
      box.height
    )), onChange(valid ? box : void 0);
  }, point = (event) => {
    let rect = preview.getBoundingClientRect();
    return {
      x: Math.round(
        Math.max(0, Math.min(1, (event.clientX - rect.left) / rect.width)) * image.width
      ),
      y: Math.round(
        Math.max(0, Math.min(1, (event.clientY - rect.top) / rect.height)) * image.height
      )
    };
  }, origin;
  preview.addEventListener("pointerdown", (event) => {
    !event.isPrimary || event.button !== 0 || (origin = point(event), preview.setPointerCapture(event.pointerId));
  }), preview.addEventListener("pointermove", (event) => {
    if (!event.isPrimary || !origin) return;
    let cursor = point(event);
    x.value = String(Math.min(image.width - 1, origin.x, cursor.x)), y.value = String(Math.min(image.height - 1, origin.y, cursor.y)), width.value = String(Math.max(1, Math.abs(origin.x - cursor.x))), height.value = String(Math.max(1, Math.abs(origin.y - cursor.y))), sync();
  }), preview.addEventListener("lostpointercapture", () => {
    origin = void 0;
  });
  for (let input of inputs) input.addEventListener("input", sync);
  return { element: body, update: sync };
}

export { captureScreenshotFile };
