'use strict';

var chunkVF3VZ76J_cjs = require('./chunk-VF3VZ76J.cjs');
var chunkAG5KC57I_cjs = require('./chunk-AG5KC57I.cjs');
var chunkPOUQZENC_cjs = require('./chunk-POUQZENC.cjs');
var lit = require('lit');

function ribbonMediaNode(host, id) {
  const root = host.closest("[data-pptx-editor-chrome]") ?? host.getRootNode();
  if (!(root instanceof Element || root instanceof Document || root instanceof ShadowRoot)) return;
  const selector = `[data-element-id="${CSS.escape(id)}"][data-pptx-element="true"]`;
  for (const wrapper of root.querySelectorAll(selector)) {
    const media = wrapper.matches("audio,video") ? wrapper : wrapper.querySelector("audio,video");
    if (media instanceof HTMLMediaElement && !media.closest('[data-pptx-chrome="slides"]'))
      return media;
  }
  return void 0;
}
function renderMediaControls(ctx, fields, media) {
  const { text, patch, number, toggle, select, color, command } = fields;
  const options = chunkVF3VZ76J_cjs.MEDIA_PLAYBACK_SECTION.fields;
  const volumeChoices = [
    ["low", text("pptx.mediaRibbon.volumeLow", "Low"), 0.33],
    ["medium", text("pptx.mediaRibbon.volumeMedium", "Medium"), 0.5],
    ["high", text("pptx.mediaRibbon.volumeHigh", "High"), 0.8],
    ["mute", text("pptx.mediaRibbon.volumeMute", "Mute"), 0]
  ];
  const volume = media.volume ?? 1;
  const volumeChoice = media.muted || volume === 0 ? "mute" : volume < 0.415 ? "low" : volume < 0.65 ? "medium" : "high";
  const fieldLabel = (id, fallback) => text(options.find((field) => field.id === id)?.labelKey ?? "", fallback);
  const local = !media.isLinked && !media.mediaMissing && Boolean(media.mediaPath || media.mediaData);
  const writable = !media.rawXml || Boolean(media.rawXml["p:nvPicPr"]);
  const unsupported = text(
    "pptx.mediaRibbon.unsupported",
    "This command requires embedded media in a picture."
  );
  const sourceRequired = text(
    "pptx.mediaRibbon.localRequired",
    "This command requires an embedded media clip."
  );
  const pictureRequired = writable ? void 0 : unsupported;
  const clipRequired = pictureRequired ?? (local ? void 0 : sourceRequired);
  const dialog = (kind) => {
    const signal = ctx.begin();
    void import('./contextual-media-dialogs-XDRVKPQO.cjs').then(
      (module) => {
        if (!signal.aborted) module.runMediaRibbonCommand(kind, ctx, fields, media, signal);
      },
      () => {
        if (!signal.aborted) ctx.close();
      }
    );
  };
  const mediaFlag = (control, key, label, reason) => toggle(
    control,
    label,
    media[key] === true,
    (enabled) => patch({ [key]: enabled }),
    reason ?? pictureRequired
  );
  switch (ctx.group) {
    case "playback.bookmarks":
      return lit.html`${command(
        "add",
        text("pptx.media.addBookmark", "Add Bookmark"),
        () => {
          const time = ribbonMediaNode(ctx.host, media.id)?.currentTime;
          const bookmarks = media.bookmarks ?? [];
          if (time === void 0 || !Number.isFinite(time) || time < 0 || time > 4294967 || bookmarks.length >= 256 || bookmarks.some((mark) => Math.round(mark.time * 1e3) === Math.round(time * 1e3)))
            return;
          const label = text("pptx.media.bookmark", "Bookmark");
          const used = new Set(bookmarks.map((mark) => mark.label));
          let index = bookmarks.length + 1;
          while (used.has(`${label} ${index}`)) index += 1;
          patch({
            bookmarks: [
              ...bookmarks,
              { id: chunkAG5KC57I_cjs.generateElementId(), time, label: `${label} ${index}` }
            ]
          });
        },
        clipRequired
      )}
			${command(
        "remove",
        text("pptx.mediaRibbon.removeBookmark", "Remove Bookmark"),
        () => dialog("remove"),
        pictureRequired ?? (media.bookmarks?.length ? void 0 : text("pptx.mediaRibbon.noBookmarks", "This clip has no bookmarks."))
      )}`;
    case "playback.editing":
      return lit.html`${command("trim", text("pptx.media.trim", "Trim"), () => dialog("trim"), clipRequired)}
			${number("fadeIn", fieldLabel("fadeInDuration", "Fade In (s)"), media.fadeInDuration ?? 0, 0, 59, 1e-3, (value) => patch({ fadeInDuration: value || void 0 }), clipRequired)}
			${number("fadeOut", fieldLabel("fadeOutDuration", "Fade Out (s)"), media.fadeOutDuration ?? 0, 0, 59, 1e-3, (value) => patch({ fadeOutDuration: value || void 0 }), clipRequired)}`;
    case "playback.options":
      return lit.html`${select(
        "volume",
        fieldLabel("volume", "Volume"),
        volumeChoice,
        volumeChoices.map(([id, label]) => [id, label]),
        (value) => {
          const choice = volumeChoices.find(([id]) => id === value);
          if (choice)
            patch(value === "mute" ? { muted: true } : { volume: choice[2], muted: false });
        },
        pictureRequired
      )}
			${select(
        "start",
        fieldLabel("start", "Start"),
        media.startMode ?? (media.autoPlay ? "auto" : "click"),
        [
          ["sequence", text("pptx.mediaRibbon.inSequence", "In Click Sequence")],
          ["auto", text("pptx.media.startAutomatically", "Automatically")],
          ["click", text("pptx.mediaRibbon.whenClicked", "When Clicked On")]
        ],
        (value) => {
          if (value !== "auto" && value !== "click" && value !== "sequence") return;
          patch({
            startMode: value,
            autoPlay: value === "auto"
          });
        },
        pictureRequired
      )}
			${mediaFlag(
        "fullScreen",
        "fullScreen",
        fieldLabel("fullScreen", "Play Full Screen"),
        media.mediaType === "audio" ? text("pptx.mediaRibbon.videoOnly", "This command is for video.") : void 0
      )}
			${mediaFlag("hide", "hideWhenNotPlaying", fieldLabel("hideWhenNotPlaying", "Hide While Not Playing"))}
			${mediaFlag("loop", "loop", text("pptx.mediaRibbon.loop", "Loop until Stopped"))}
			${mediaFlag("rewind", "rewindAfterPlaying", text("pptx.mediaRibbon.rewind", "Rewind after Playing"))}
			${mediaFlag(
        "across",
        "playAcrossSlides",
        fieldLabel("playAcrossSlides", "Play Across Slides"),
        media.mediaType !== "audio" ? text("pptx.mediaRibbon.audioOnly", "This command is for audio.") : void 0
      )}`;
    case "videoFormat.poster":
      return lit.html`${command("current", text("pptx.mediaRibbon.currentFrame", "Current Frame"), () => dialog("current"), clipRequired)}
			${command("file", text("pptx.mediaRibbon.fromFile", "Image from File"), () => dialog("poster"), pictureRequired)}
			${command("reset", text("pptx.mediaRibbon.resetPoster", "Reset Poster Frame"), () => dialog("reset"), clipRequired)}`;
    case "audioFormat.pictureStyles":
    case "videoFormat.pictureStyles":
      return lit.html`${color(
        "border",
        text("pptx.pictureFormat.border", "Picture Border"),
        media.shapeStyle?.strokeColor ?? "#000000",
        (strokeColor) => patch({
          shapeStyle: {
            ...media.shapeStyle,
            strokeColor,
            strokeColorXml: void 0,
            strokeFillMode: "solid",
            strokeWidth: media.shapeStyle?.strokeWidth || 1
          }
        }),
        pictureRequired
      )}`;
    case "audioFormat.arrange":
    case "videoFormat.arrange":
      return command(
        "rotateRight",
        text("pptx.pictureFormat.rotateRight", "Rotate Right 90\xB0"),
        () => patch({ rotation: ((media.rotation ?? 0) + 90) % 360 }),
        chunkPOUQZENC_cjs.canInteractWithElement(media, "rotate") ? void 0 : fields.unavailable,
        "rotate-right"
      );
    case "audioFormat.size":
    case "videoFormat.size": {
      const resize = chunkPOUQZENC_cjs.canInteractWithElement(media, "resize") ? void 0 : fields.unavailable;
      return lit.html`${number("width", text("pptx.arrange.width", "Width"), media.width, 1, 9600, "any", (width) => patch({ width }), resize)}
			${number("height", text("pptx.arrange.height", "Height"), media.height, 1, 9600, "any", (height) => patch({ height }), resize)}
			${ctx.group === "videoFormat.size" ? command(
        "crop",
        text("pptx.image.crop", "Crop"),
        () => dialog("crop"),
        pictureRequired ?? (chunkPOUQZENC_cjs.canInteractWithElement(media, "crop") ? void 0 : fields.unavailable)
      ) : lit.nothing}`;
    }
    default:
      return lit.nothing;
  }
}

exports.renderMediaControls = renderMediaControls;
exports.ribbonMediaNode = ribbonMediaNode;
