'use strict';

// src/pptx/export/video-plan.ts
function planVideoSegments(opts) {
  const { totalSlides, slideDurationMs = 3e3, slideTimingsMs, fps = 30 } = opts;
  const frameIntervalMs = 1e3 / fps;
  const plans = [];
  for (let i = 0; i < totalSlides; i++) {
    const durationMs = slideTimingsMs?.[i] ?? slideDurationMs;
    const frameCount = Math.max(1, Math.ceil(durationMs / frameIntervalMs));
    plans.push({ slideIndex: i, durationMs, fps, frameCount });
  }
  return plans;
}
var WEBM_MIME_CANDIDATES = [
  "video/webm;codecs=vp9",
  "video/webm;codecs=vp8",
  "video/webm"
];
function pickSupportedMimeType(candidates) {
  if (candidates.length === 0) {
    throw new Error("[video-plan] pickSupportedMimeType: candidates must not be empty");
  }
  if (typeof MediaRecorder === "undefined" || typeof MediaRecorder.isTypeSupported !== "function") {
    return candidates[0];
  }
  for (const mime of candidates) {
    if (MediaRecorder.isTypeSupported(mime)) {
      return mime;
    }
  }
  return candidates[candidates.length - 1];
}
function fpsToFrameIntervalMs(fps) {
  if (fps <= 0) {
    throw new RangeError("[video-plan] fpsToFrameIntervalMs: fps must be > 0");
  }
  return 1e3 / fps;
}
function segmentFrameCount(durationMs, fps) {
  if (fps <= 0) {
    throw new RangeError("[video-plan] segmentFrameCount: fps must be > 0");
  }
  return Math.max(1, Math.ceil(durationMs / (1e3 / fps)));
}
function stopCaptureStream(stream) {
  for (const track of stream.getTracks()) {
    track.stop();
  }
}

exports.WEBM_MIME_CANDIDATES = WEBM_MIME_CANDIDATES;
exports.fpsToFrameIntervalMs = fpsToFrameIntervalMs;
exports.pickSupportedMimeType = pickSupportedMimeType;
exports.planVideoSegments = planVideoSegments;
exports.segmentFrameCount = segmentFrameCount;
exports.stopCaptureStream = stopCaptureStream;
