'use strict';

// src/pptx/render/media-trim-range.ts
function mediaTrimEndAbsoluteMs(durationMs, trimEndMs) {
  if (durationMs <= 0) {
    return trimEndMs;
  }
  return trimEndMs > 0 ? Math.min(durationMs, Math.max(0, durationMs - trimEndMs)) : durationMs;
}
function mediaTrimEndMsFromAbsoluteMs(durationMs, absoluteEndMs) {
  if (durationMs <= 0) {
    return 0;
  }
  return Math.max(0, durationMs - Math.min(durationMs, Math.max(0, absoluteEndMs)));
}
function validateMediaTrimRange(trimStartMs, trimEndMs, durationMs) {
  if (trimStartMs < 0 || trimEndMs < 0) {
    return "negative";
  }
  if (durationMs > 0 && (trimStartMs > durationMs || trimEndMs > durationMs)) {
    return "beyondDuration";
  }
  if (durationMs > 0 && trimEndMs > 0 && trimStartMs >= durationMs - trimEndMs) {
    return "startAfterEnd";
  }
  return null;
}
function trimmedMediaDurationMs(trimStartMs, trimEndMs, durationMs) {
  if (durationMs <= 0) {
    return durationMs;
  }
  const effectiveEnd = mediaTrimEndAbsoluteMs(durationMs, trimEndMs);
  if (effectiveEnd <= trimStartMs) {
    return durationMs;
  }
  return effectiveEnd - trimStartMs;
}

// src/pptx/render/media-trim-timeline.ts
function clamp(value, minimum, maximum) {
  return Math.min(maximum, Math.max(minimum, value));
}
function formatMediaTime(seconds, fractionDigits = 1) {
  const safeSeconds = Number.isFinite(seconds) ? Math.max(0, seconds) : 0;
  const scale = 10 ** fractionDigits;
  const total = Math.round(safeSeconds * scale);
  const minutes = Math.floor(total / (60 * scale));
  const wholeSeconds = Math.floor(total / scale) % 60;
  const fraction = String(total % scale).padStart(fractionDigits, "0");
  return `${minutes}:${String(wholeSeconds).padStart(2, "0")}.${fraction}`;
}
function formatMediaBookmarkTime(seconds) {
  return formatMediaTime(seconds, 2);
}
function parseMediaBookmarkTime(value, previous) {
  const text = value.trim();
  if (previous !== void 0 && text === formatMediaBookmarkTime(previous)) return previous;
  const match = /^(?:(\d+):([0-5]\d(?:\.\d+)?)|(\d+(?:\.\d+)?))$/u.exec(text);
  if (!match) return void 0;
  const seconds = match[3] === void 0 ? Number(match[1]) * 60 + Number(match[2]) : Number(match[3]);
  return Number.isFinite(seconds) ? seconds : void 0;
}
function mediaTrimEndSeconds(durationSeconds, trimEndMs) {
  const duration = Math.max(0, durationSeconds);
  return trimEndMs > 0 ? clamp(duration - trimEndMs / 1e3, 0, duration) : duration;
}
function mediaTrimEndMsFromSeconds(durationSeconds, endSeconds) {
  const duration = Math.max(0, durationSeconds);
  return Math.max(0, duration - clamp(endSeconds, 0, duration)) * 1e3;
}
function mediaTimeFromPointer(clientX, barLeft, barWidth, durationSeconds) {
  if (barWidth <= 0 || durationSeconds <= 0) {
    return 0;
  }
  return clamp((clientX - barLeft) / barWidth, 0, 1) * durationSeconds;
}
function mediaTimelineGeometry(durationSeconds, trimStartMs, trimEndMs, currentTimeSeconds) {
  const duration = durationSeconds > 0 ? durationSeconds : 1;
  const startSeconds = clamp(trimStartMs / 1e3, 0, duration);
  const requestedEnd = trimEndMs > 0 ? duration - trimEndMs / 1e3 : duration;
  const endSeconds = clamp(requestedEnd, startSeconds, duration);
  return {
    startPercent: startSeconds / duration * 100,
    endPercent: endSeconds / duration * 100,
    playheadPercent: clamp(currentTimeSeconds / duration * 100, 0, 100)
  };
}
function mediaTrimRangeForDrag(handle, pointerTimeSeconds, durationSeconds, trimStartMs, trimEndMs, minimumGapSeconds = 0.1) {
  const duration = Math.max(0, durationSeconds);
  const startSeconds = clamp(trimStartMs / 1e3, 0, duration);
  const endSeconds = trimEndMs > 0 ? clamp(duration - trimEndMs / 1e3, 0, duration) : duration;
  if (handle === "start") {
    const latestStart = Math.max(0, endSeconds - minimumGapSeconds);
    return {
      trimStartMs: clamp(pointerTimeSeconds, 0, latestStart) * 1e3,
      trimEndMs
    };
  }
  const earliestEnd = Math.min(duration, startSeconds + minimumGapSeconds);
  const newEndSeconds = clamp(pointerTimeSeconds, earliestEnd, duration);
  return {
    trimStartMs,
    trimEndMs: (duration - newEndSeconds) * 1e3
  };
}

exports.formatMediaBookmarkTime = formatMediaBookmarkTime;
exports.formatMediaTime = formatMediaTime;
exports.mediaTimeFromPointer = mediaTimeFromPointer;
exports.mediaTimelineGeometry = mediaTimelineGeometry;
exports.mediaTrimEndAbsoluteMs = mediaTrimEndAbsoluteMs;
exports.mediaTrimEndMsFromAbsoluteMs = mediaTrimEndMsFromAbsoluteMs;
exports.mediaTrimEndMsFromSeconds = mediaTrimEndMsFromSeconds;
exports.mediaTrimEndSeconds = mediaTrimEndSeconds;
exports.mediaTrimRangeForDrag = mediaTrimRangeForDrag;
exports.parseMediaBookmarkTime = parseMediaBookmarkTime;
exports.trimmedMediaDurationMs = trimmedMediaDurationMs;
exports.validateMediaTrimRange = validateMediaTrimRange;
