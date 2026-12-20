// src/form/display-capture.ts
function canCaptureDisplay() {
  return typeof globalThis.navigator?.mediaDevices?.getDisplayMedia == "function";
}
async function openDisplayCapture(audio, signal, pointer) {
  try {
      let stream = await navigator.mediaDevices.getDisplayMedia({
        video: {
          width: { ideal: 1920 },
          frameRate: { ideal: 30 },
          ...pointer === void 0 ? {} : { cursor: pointer ? "always" : "never" }
        },
        audio
      });
      if (!signal?.aborted) return stream;
      stopDisplayCapture(stream);
      return;
    } catch (error) {
      if (error instanceof DOMException && ["AbortError", "NotAllowedError"].includes(error.name))
        return;
      throw error;
    }
}
function stopDisplayCapture(stream) {
  for (let track of stream.getTracks()) track.stop();
}
async function captureDisplayFrame(doc) {
  let stream = await openDisplayCapture(false);
  if (stream)
    try {
      let preview = await previewDisplay(doc, stream);
      return preview.release(), preview.image;
    } finally {
      stopDisplayCapture(stream);
    }
}
async function previewDisplay(doc, stream) {
  let video = doc.createElement("video");
  video.muted = true, video.playsInline = true, video.srcObject = stream;
  try {
    await playCapturePreview(video, stream);
    let { videoWidth, videoHeight } = video;
    if (!(videoWidth > 0 && videoHeight > 0)) throw new Error("No screen frame available");
    let scale = Math.min(1, 4096 / Math.max(videoWidth, videoHeight)), canvas = doc.createElement("canvas");
    canvas.width = Math.max(1, Math.round(videoWidth * scale)), canvas.height = Math.max(1, Math.round(videoHeight * scale));
    let context = canvas.getContext("2d");
    if (!context) throw new Error("Could not render screen frame");
    return context.drawImage(video, 0, 0, canvas.width, canvas.height), {
      image: canvas,
      video,
      release: () => {
        video.srcObject = null;
      }
    };
  } catch (error) {
    throw video.srcObject = null, error;
  }
}
function playCapturePreview(video, stream) {
  return new Promise((resolve, reject) => {
    let track = stream.getVideoTracks()[0], failure = () => finish(new Error("No screen frame available")), timeout = setTimeout(failure, 8e3);
    function finish(error) {
      clearTimeout(timeout), track?.removeEventListener("ended", failure), error ? reject(error) : resolve();
    }
    track?.addEventListener("ended", failure, { once: true }), video.play().then(() => finish(), finish);
  });
}

export { canCaptureDisplay, captureDisplayFrame };
