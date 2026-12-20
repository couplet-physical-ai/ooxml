'use strict';

// src/pptx/render/inspector/media-playback-fields.ts
var MAX_FADE_SECONDS = 59;
var START_OPTIONS = [
  { value: "onClick", labelKey: "pptx.media.startOnClick" },
  { value: "sequence", labelKey: "pptx.mediaRibbon.inSequence" },
  { value: "auto", labelKey: "pptx.media.startAutomatically" }
];
var mediaOf = (element) => element.type === "media" ? element : void 0;
var mediaPatch = (element, patch) => element.type === "media" ? patch : {};
function flag(id, labelKey, visibleWhen) {
  const field = {
    id,
    kind: "toggle",
    labelKey,
    testId: `media-${id}`,
    read: (element) => mediaOf(element)?.[id] === true,
    write: (element, value) => mediaPatch(element, {
      [id]: value === true || void 0
    })
  };
  if (visibleWhen) {
    field.visibleWhen = (element) => visibleWhen(mediaOf(element));
  }
  return field;
}
function fade(id, labelKey) {
  return {
    id,
    kind: "number",
    labelKey,
    min: 0,
    max: MAX_FADE_SECONDS,
    step: 0.25,
    testId: `media-${id}`,
    read: (element) => mediaOf(element)?.[id] ?? 0,
    write: (element, value) => mediaPatch(element, { [id]: Number(value) || void 0 })
  };
}
var MEDIA_PLAYBACK_SECTION = {
  id: "mediaPlayback",
  fields: [
    {
      id: "volume",
      kind: "percent",
      labelKey: "pptx.media.volume",
      step: 1,
      unit: "%",
      decimals: 0,
      wide: true,
      testId: "media-volume",
      read: (element) => (mediaOf(element)?.muted ? 0 : mediaOf(element)?.volume ?? 1) * 100,
      write: (element, value) => mediaPatch(element, {
        volume: Number(value) / 100,
        ...mediaOf(element)?.muted && { muted: false }
      })
    },
    {
      id: "start",
      kind: "select",
      labelKey: "pptx.media.startTrigger",
      options: START_OPTIONS,
      wide: true,
      testId: "media-start",
      read: (element) => mediaOf(element)?.startMode === "sequence" ? "sequence" : mediaOf(element)?.autoPlay ? "auto" : "onClick",
      write: (element, value) => mediaPatch(element, {
        startMode: value === "auto" || value === "sequence" ? value : "click",
        autoPlay: value === "auto"
      })
    },
    flag(
      "playAcrossSlides",
      "pptx.media.playAcrossSlides",
      (media) => media?.mediaType === "audio"
    ),
    flag("loop", "pptx.media.loop"),
    flag("fullScreen", "pptx.media.fullScreen", (media) => media?.mediaType !== "audio"),
    flag("hideWhenNotPlaying", "pptx.media.hideWhenNotPlaying"),
    fade("fadeInDuration", "pptx.media.fadeIn"),
    fade("fadeOutDuration", "pptx.media.fadeOut"),
    {
      id: "playbackSpeed",
      kind: "number",
      labelKey: "pptx.media.playbackSpeed",
      min: 0.25,
      max: 4,
      step: 0.25,
      wide: true,
      testId: "media-playbackSpeed",
      read: (element) => mediaOf(element)?.playbackSpeed ?? 1,
      write: (element, value) => mediaPatch(element, { playbackSpeed: Number(value) === 1 ? void 0 : Number(value) })
    }
  ]
};
var MEDIA_PLAYBACK_SECTIONS = [MEDIA_PLAYBACK_SECTION];

exports.MEDIA_PLAYBACK_SECTION = MEDIA_PLAYBACK_SECTION;
exports.MEDIA_PLAYBACK_SECTIONS = MEDIA_PLAYBACK_SECTIONS;
