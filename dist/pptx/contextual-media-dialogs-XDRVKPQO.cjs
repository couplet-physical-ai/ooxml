'use strict';

var chunkV5PLSQCZ_cjs = require('./chunk-V5PLSQCZ.cjs');
var chunkJKIRL6YJ_cjs = require('./chunk-JKIRL6YJ.cjs');
var chunkGLPYTOQG_cjs = require('./chunk-GLPYTOQG.cjs');
require('./chunk-VF3VZ76J.cjs');
require('./chunk-AG5KC57I.cjs');
var chunkH2E3V352_cjs = require('./chunk-H2E3V352.cjs');
require('./chunk-AATKGZ5D.cjs');
require('./chunk-RJOR6XNG.cjs');
var chunkRC3VAESC_cjs = require('./chunk-RC3VAESC.cjs');
require('./chunk-XENKDXY6.cjs');
require('./chunk-YKQC6SDC.cjs');
require('./chunk-POUQZENC.cjs');
require('./chunk-TZF262D7.cjs');
require('./chunk-3CBZLIWH.cjs');
var pptx = require('ooxml-core/pptx');

function runMediaRibbonCommand(kind, ctx, fields, media, signal) {
  const { host } = ctx;
  const close = () => {
    if (!signal.aborted) ctx.close();
  };
  const { text } = fields;
  const doc = host.ownerDocument;
  const body = doc.createElement("div");
  body.style.cssText = "display:grid;gap:12px";
  const status = doc.createElement("div");
  status.setAttribute("role", "status");
  body.append(status);
  const video = chunkV5PLSQCZ_cjs.ribbonMediaNode(host, media.id);
  const patch = (value) => {
    if (!signal.aborted) fields.patch(value);
    close();
  };
  const title = {
    trim: text("pptx.media.trim", "Trim"),
    remove: text("pptx.mediaRibbon.removeBookmark", "Remove Bookmark"),
    poster: text("pptx.mediaRibbon.fromFile", "Image from File"),
    current: text("pptx.mediaRibbon.currentFrame", "Current Frame"),
    reset: text("pptx.mediaRibbon.resetPoster", "Reset Poster Frame"),
    crop: text("pptx.image.crop", "Crop")
  }[kind];
  let apply = () => {
  };
  const focus = chunkRC3VAESC_cjs.modalActiveElement(host.getRootNode());
  const frame = chunkH2E3V352_cjs.createInsertDialogFrame(host, body, () => apply(), close);
  frame.dialog.dataset.mediaRibbonDialog = kind;
  signal.addEventListener(
    "abort",
    () => {
      frame.dialog.close();
      frame.dialog.remove();
      if (focus instanceof HTMLElement) queueMicrotask(() => focus.isConnected && focus.focus());
    },
    { once: true }
  );
  const sync = (valid) => frame.sync(
    title,
    text("pptx.common.close", "Close"),
    text("pptx.common.cancel", "Cancel"),
    text("pptx.common.apply", "Apply"),
    valid
  );
  const field = (label, input) => {
    const wrapper = doc.createElement("label");
    wrapper.style.cssText = "display:flex;gap:8px;align-items:center";
    wrapper.append(label, input);
    body.append(wrapper);
  };
  const number = (label, value, max) => {
    const input = doc.createElement("input");
    input.type = "number";
    input.min = "0";
    input.max = String(max);
    input.step = "any";
    input.required = true;
    input.value = String(value);
    field(label, input);
    return input;
  };
  const fail = () => {
    status.textContent = text(
      "pptx.mediaRibbon.sourceUnavailable",
      "The media preview or image is unavailable."
    );
    sync(false);
  };
  sync(false);
  frame.dialog.show();
  switch (kind) {
    case "trim": {
      const duration = video?.duration || media.metadata?.duration || 0;
      if (!Number.isFinite(duration) || duration <= 0 || duration > 4294967) return fail();
      const durationMs = Math.round(duration * 1e3);
      const start = number(
        `${text("pptx.media.trimStart", "Trim Start")} (s)`,
        (media.trimStartMs ?? 0) / 1e3,
        duration
      );
      const end = number(
        `${text("pptx.media.trimEnd", "Trim End")} (s)`,
        chunkJKIRL6YJ_cjs.mediaTrimEndAbsoluteMs(durationMs, media.trimEndMs ?? 0) / 1e3,
        duration
      );
      const valid = () => start.validity.valid && end.validity.valid && Math.round(start.valueAsNumber * 1e3) < Math.round(end.valueAsNumber * 1e3);
      body.addEventListener("input", () => sync(valid()));
      apply = () => {
        if (!valid()) return;
        patch({
          trimStartMs: Math.round(start.valueAsNumber * 1e3) || void 0,
          trimEndMs: chunkJKIRL6YJ_cjs.mediaTrimEndMsFromAbsoluteMs(durationMs, Math.round(end.valueAsNumber * 1e3)) || void 0
        });
      };
      sync(valid());
      return;
    }
    case "remove": {
      const input = doc.createElement("pptx-ui-select");
      const label = text("pptx.media.bookmark", "Bookmark");
      input.setAttribute("aria-label", label);
      const bookmarks = (media.bookmarks ?? []).slice(0, 256);
      for (const mark of bookmarks) {
        const option = doc.createElement("option");
        option.value = mark.id;
        option.textContent = `${mark.label} (${chunkJKIRL6YJ_cjs.formatMediaBookmarkTime(mark.time)})`;
        input.append(option);
      }
      field(label, input);
      input.value = bookmarks[0]?.id ?? "";
      apply = () => patch({ bookmarks: media.bookmarks?.filter((mark) => mark.id !== input.value) });
      sync(Boolean(input.value));
      return;
    }
    case "poster": {
      const input = doc.createElement("input");
      input.type = "file";
      input.accept = "image/png,image/jpeg";
      field(text("pptx.pictureFormat.chooseRaster", "Choose a PNG or JPEG"), input);
      input.addEventListener("change", () => sync(Boolean(input.files?.[0])));
      apply = () => {
        const file = input.files?.[0];
        if (!file || file.size > pptx.MAX_PICTURE_EDIT_BYTES) return fail();
        input.disabled = true;
        sync(false);
        void file.arrayBuffer().then((bytes) => {
          signal.throwIfAborted();
          const header = pptx.readPictureRasterHeader(bytes);
          if (!header) throw new Error("Unsupported poster image");
          return chunkGLPYTOQG_cjs.pictureDataUrl(file.slice(0, file.size, header.type));
        }).then(
          (data) => patch({ posterFrameData: data, posterFramePath: void 0 }),
          () => {
            if (signal.aborted) return;
            input.disabled = false;
            fail();
          }
        );
      };
      return;
    }
    case "current":
    case "reset": {
      if (!(video instanceof HTMLVideoElement) || !video.videoWidth || !video.videoHeight || !/^(?:blob:|data:video\/)/u.test(video.currentSrc))
        return fail();
      void captureFrame(video, kind === "reset", signal).then(
        (data) => patch({ posterFrameData: data, posterFramePath: void 0 }),
        () => {
          if (!signal.aborted) fail();
        }
      );
      return;
    }
    case "crop": {
      const inputs = {
        cropLeft: number(
          text("pptx.image.cropLeft", "Crop Left") + " %",
          (media.cropLeft ?? 0) * 100,
          99
        ),
        cropRight: number(
          text("pptx.image.cropRight", "Crop Right") + " %",
          (media.cropRight ?? 0) * 100,
          99
        ),
        cropTop: number(
          text("pptx.image.cropTop", "Crop Top") + " %",
          (media.cropTop ?? 0) * 100,
          99
        ),
        cropBottom: number(
          text("pptx.image.cropBottom", "Crop Bottom") + " %",
          (media.cropBottom ?? 0) * 100,
          99
        )
      };
      const valid = () => Object.values(inputs).every((input) => input.validity.valid) && inputs.cropLeft.valueAsNumber + inputs.cropRight.valueAsNumber < 100 && inputs.cropTop.valueAsNumber + inputs.cropBottom.valueAsNumber < 100;
      body.addEventListener("input", () => sync(valid()));
      apply = () => {
        if (valid())
          patch(
            Object.fromEntries(
              Object.entries(inputs).map(([key, input]) => [key, input.valueAsNumber / 100])
            )
          );
      };
      sync(valid());
    }
  }
}
async function captureFrame(video, reset, signal) {
  const ratio = Math.min(1, 1280 / Math.max(video.videoWidth, video.videoHeight));
  const width = Math.max(1, Math.round(video.videoWidth * ratio));
  const height = Math.max(1, Math.round(video.videoHeight * ratio));
  const position = video.currentTime;
  const seek = reset && position !== 0;
  const preload = video.preload;
  const finished = new AbortController();
  const deadline = AbortSignal.any([signal, finished.signal, AbortSignal.timeout(4e3)]);
  const waitFor = (event) => new Promise((resolve, reject) => {
    deadline.throwIfAborted();
    video.addEventListener(event, () => resolve(), { once: true, signal: deadline });
    deadline.addEventListener("abort", () => reject(deadline.reason), { once: true });
  });
  try {
    if (seek) {
      const ready = waitFor("seeked");
      video.currentTime = 0;
      await ready;
    }
    if (video.readyState < HTMLMediaElement.HAVE_CURRENT_DATA) {
      const ready = waitFor("loadeddata");
      video.preload = "auto";
      await ready;
    }
    signal.throwIfAborted();
    const canvas = new OffscreenCanvas(width, height);
    const context = canvas.getContext("2d");
    if (!context || video.readyState < 2) throw new Error("Media frame is unavailable");
    context.drawImage(video, 0, 0, width, height);
    return chunkGLPYTOQG_cjs.pictureDataUrl(await canvas.convertToBlob({ type: "image/png" }));
  } finally {
    finished.abort();
    video.preload = preload;
    if (seek) video.currentTime = position;
  }
}

exports.runMediaRibbonCommand = runMediaRibbonCommand;
