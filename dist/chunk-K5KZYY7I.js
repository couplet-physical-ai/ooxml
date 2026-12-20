'use strict';

var i18n$1 = require('ooxml-core/i18n');
var i18n = require('ooxml-ui/pptx/i18n');
var React8 = require('react');
var jsxRuntime = require('react/jsx-runtime');
var pptx = require('ooxml-ui/pptx');
var clsx = require('clsx');
var tailwindMerge = require('tailwind-merge');
var lu = require('react-icons/lu');
var pptx$1 = require('ooxml-core/pptx');

function _interopDefault (e) { return e && e.__esModule ? e : { default: e }; }

var React8__default = /*#__PURE__*/_interopDefault(React8);

// src/viewer/i18n/provider.tsx
var ViewerI18nContext = /* @__PURE__ */ React8.createContext(null);
var PptxI18nContext = /* @__PURE__ */ React8.createContext(null);
var NO_LOCALE_CONTROLS = {
  localeCode: "en",
  locales: [],
  selectLocale: () => {
  },
  languageSelectable: true
};
var ViewerLocaleControlsContext = /* @__PURE__ */ React8.createContext(NO_LOCALE_CONTROLS);
var asMessageParams = (params) => params;
function withEnglishFallback(translate) {
  return (key, defaultOrParams) => {
    const params = typeof defaultOrParams === "string" ? { defaultValue: defaultOrParams } : defaultOrParams;
    let text;
    try {
      text = params === void 0 ? translate(key) : translate(key, params);
    } catch {
      text = void 0;
    }
    const found = text && text !== key ? text : i18n.translationsEn[key] ?? params?.defaultValue;
    return typeof found === "string" ? i18n$1.interpolate(found, asMessageParams(params), "double") : i18n.keyToLabel(key);
  };
}
var BUILT_IN_ENGLISH = {
  t: withEnglishFallback(() => void 0),
  locale: "en"
};
function PptxI18nProvider({
  translate,
  locale,
  children
}) {
  const state = React8.useMemo(
    () => ({ t: withEnglishFallback(translate), locale }),
    [translate, locale]
  );
  return /* @__PURE__ */ jsxRuntime.jsx(PptxI18nContext.Provider, { value: state, children });
}

// src/viewer/i18n/host-i18next.ts
var registered = null;
function registerHostI18next(useHostI18next) {
  registered ??= useHostI18next;
}
function registeredHostI18next() {
  return registered;
}
function hostInstanceLanguage(i18n) {
  const { resolvedLanguage, language } = i18n;
  if (typeof resolvedLanguage === "string") {
    return resolvedLanguage;
  }
  return typeof language === "string" ? language : void 0;
}
function useRegisteredHostI18next() {
  if (!registered) {
    throw new Error("No react-i18next source is registered");
  }
  return registered();
}

// src/viewer/i18n/use-translation.ts
function useHostTranslation() {
  const host = useRegisteredHostI18next();
  const t = host?.t;
  const language = (host && hostInstanceLanguage(host.i18n)) ?? "en";
  return React8.useMemo(() => t ? { t, locale: language } : null, [t, language]);
}
function useTranslation() {
  const fromRoot = React8.useContext(ViewerI18nContext);
  const provided = React8.useContext(PptxI18nContext);
  const resolved = fromRoot ?? provided;
  const [readsHost] = React8.useState(() => resolved === null && registeredHostI18next() !== null);
  const host = readsHost ? useHostTranslation() : null;
  return resolved ?? host ?? BUILT_IN_ENGLISH;
}
function getAnimationInitialStyle(preset, nativeAnimation) {
  return pptx.getAnimationInitialStyle(preset, nativeAnimation);
}
function cn(...inputs) {
  return tailwindMerge.twMerge(clsx.clsx(inputs));
}
function cloneHistorySnapshot(snapshot) {
  const clone = pptx.cloneHistorySnapshot(
    snapshot
  );
  return {
    ...clone,
    ...snapshot.theme ? { theme: structuredClone(snapshot.theme) } : {},
    ...snapshot.sections ? { sections: structuredClone(snapshot.sections) } : {}
  };
}
var DEFAULT_CANVAS_WIDTH = 1280;
var DEFAULT_CANVAS_HEIGHT = 720;
var MIN_ELEMENT_SIZE = 12;
var DEFAULT_BODY_INSET_TB_PX = 45720 / 9525;
var DEFAULT_TEXT_COLOR = "#111827";
var DEFAULT_FILL_COLOR = "#3b82f6";
var DEFAULT_STROKE_COLOR = "#1f2937";
var DEFAULT_FONT_FAMILY = '"Segoe UI", "Helvetica Neue", Arial, sans-serif';
var DEFAULT_TEXT_FONT_SIZE = 24;
var HYPERLINK_COLOR = "#0563C1";
var DEFAULT_TABLE_ROWS = 3;
var DEFAULT_TABLE_COLUMNS = 3;
var GRID_SIZE = 8;
var SLIDE_NAV_THUMBNAIL_WIDTH = 156;
var UNGROUPED_SECTION_ID = "__ungrouped__";
var DEFAULT_SECTION_GROUP_ID = "default";
var SHORTCUT_REFERENCE_ITEMS = pptx.VIEWER_SHORTCUT_REFERENCE;
var ANIMATION_PRESET_OPTIONS = [
  { value: "fadeIn", label: "Fade In", i18nKey: "pptx.animation.preset.fadeIn" },
  { value: "flyIn", label: "Fly In", i18nKey: "pptx.animation.preset.flyIn" },
  { value: "zoomIn", label: "Zoom In", i18nKey: "pptx.animation.preset.zoomIn" },
  { value: "fadeOut", label: "Fade Out", i18nKey: "pptx.animation.preset.fadeOut" },
  { value: "flyOut", label: "Fly Out", i18nKey: "pptx.animation.preset.flyOut" },
  { value: "zoomOut", label: "Zoom Out", i18nKey: "pptx.animation.preset.zoomOut" },
  { value: "spin", label: "Spin", i18nKey: "pptx.animation.preset.spin" },
  { value: "pulse", label: "Pulse", i18nKey: "pptx.animation.preset.pulse" },
  { value: "colorWave", label: "Color Wave", i18nKey: "pptx.animation.preset.colorWave" },
  { value: "bounce", label: "Bounce", i18nKey: "pptx.animation.preset.bounce" },
  { value: "flash", label: "Flash", i18nKey: "pptx.animation.preset.flash" },
  { value: "growShrink", label: "Grow/Shrink", i18nKey: "pptx.animation.preset.growShrink" },
  { value: "teeter", label: "Teeter", i18nKey: "pptx.animation.preset.teeter" }
];
var GLYPH_COMPONENTS = {
  square: lu.LuSquare,
  circle: lu.LuCircle,
  database: lu.LuDatabase,
  diamond: lu.LuDiamond,
  minus: lu.LuMinus,
  moveRight: lu.LuMoveRight,
  plus: lu.LuPlus,
  triangle: lu.LuTriangle
};
var SHAPE_PRESETS = /* @__PURE__ */ pptx.SHAPE_PRESET_DEFS.map((def) => ({
  type: def.type,
  label: def.label,
  i18nKey: def.i18nKey,
  icon: React8__default.default.createElement(GLYPH_COMPONENTS[def.glyph], {
    className: def.glyphClass ? `w-3.5 h-3.5 ${def.glyphClass}` : "w-3.5 h-3.5"
  })
}));
var CONNECTOR_ARROW_OPTIONS = [
  { value: "none", label: "None", i18nKey: "pptx.arrowhead.none" },
  { value: "triangle", label: "Triangle", i18nKey: "pptx.arrowhead.triangle" },
  { value: "stealth", label: "Stealth", i18nKey: "pptx.arrowhead.stealth" },
  { value: "diamond", label: "Diamond", i18nKey: "pptx.arrowhead.diamond" },
  { value: "oval", label: "Oval", i18nKey: "pptx.arrowhead.oval" },
  { value: "arrow", label: "Open Arrow", i18nKey: "pptx.arrowhead.openArrow" }
];
var ARROW_SIZE_OPTIONS = [
  { value: "sm", label: "Small", i18nKey: "pptx.connectorOptions.sizeSmall" },
  { value: "med", label: "Medium", i18nKey: "pptx.connectorOptions.sizeMedium" },
  { value: "lg", label: "Large", i18nKey: "pptx.connectorOptions.sizeLarge" }
];

// src/viewer/utils/shape-types.tsx
function getShapeType(shapeType) {
  if (!shapeType) {
    return "rect";
  }
  const normalized = shapeType.toLowerCase();
  if (normalized === "rect") {
    return "rect";
  }
  if (normalized === "roundrect") {
    return "roundRect";
  }
  if (normalized === "ellipse" || normalized === "oval") {
    return "ellipse";
  }
  if (normalized === "cylinder" || normalized === "can") {
    return "cylinder";
  }
  if (normalized === "triangle") {
    return "triangle";
  }
  if (normalized === "rttriangle") {
    return "rtTriangle";
  }
  if (normalized === "diamond") {
    return "diamond";
  }
  if (normalized === "line") {
    return "line";
  }
  if (normalized === "parallelogram") {
    return "parallelogram";
  }
  if (normalized === "trapezoid") {
    return "trapezoid";
  }
  if (normalized === "pentagon") {
    return "pentagon";
  }
  if (normalized === "hexagon") {
    return "hexagon";
  }
  if (normalized === "octagon") {
    return "octagon";
  }
  if (normalized === "chevron") {
    return "chevron";
  }
  if (normalized === "star5") {
    return "star5";
  }
  if (normalized === "star6") {
    return "star6";
  }
  if (normalized === "star8") {
    return "star8";
  }
  if (normalized === "plus") {
    return "plus";
  }
  if (normalized === "heart") {
    return "heart";
  }
  if (normalized === "cloud") {
    return "cloud";
  }
  if (normalized === "sun") {
    return "sun";
  }
  if (normalized === "moon") {
    return "moon";
  }
  if (normalized === "pie") {
    return "pie";
  }
  if (normalized === "plaque") {
    return "plaque";
  }
  if (normalized === "teardrop") {
    return "teardrop";
  }
  if (normalized === "rtarrow" || normalized === "rightarrow") {
    return "rtArrow";
  }
  if (normalized === "leftarrow") {
    return "leftArrow";
  }
  if (normalized === "uparrow") {
    return "upArrow";
  }
  if (normalized === "downarrow") {
    return "downArrow";
  }
  if (normalized.includes("connector") && !normalized.startsWith("flowchart")) {
    return "connector";
  }
  if (normalized === "connector") {
    return "connector";
  }
  return "rect";
}
function isConnectorOrLineElement(element) {
  if (element.type === "connector") {
    return true;
  }
  if (!pptx$1.hasShapeProperties(element)) {
    return false;
  }
  const st = getShapeType(element.shapeType);
  return st === "connector" || st === "line" || element.shapeType === "line";
}
function getImageMaskStyle(element) {
  if (!pptx$1.hasShapeProperties(element)) {
    return void 0;
  }
  const geometry = pptx.resolveShapeGeometry(element);
  if (geometry.kind === "borderRadius") {
    return { borderRadius: geometry.radius };
  }
  return geometry.kind === "clipPath" ? { clipPath: geometry.clipPath } : void 0;
}
function getImageRenderStyle(element) {
  const fit = pptx.getImageFitStyle(element);
  const counterTransform = pptx.getImageFillCounterTransform(element, Boolean(fit.transform));
  return {
    // A translated/scaled crop, or a rotWithShape=false counter-transform,
    // must be masked by the stationary wrapper, not by the moving/counter-
    // transformed bitmap itself.
    ...fit.transform || counterTransform ? {} : getImageMaskStyle(element) || {},
    ...fit,
    ...counterTransform ? { transform: counterTransform, transformOrigin: "center" } : {}
  };
}
function getImageSurfaceMaskStyle(element) {
  const mask = getImageMaskStyle(element);
  return {
    overflow: "hidden",
    borderRadius: mask?.borderRadius,
    clipPath: mask?.clipPath ?? getCropShapeClipPath(element)
  };
}
function getImageSurfaceStyle(element) {
  const fill = pptx$1.hasShapeProperties(element) ? pptx.getComputedFillStyle(element) : void 0;
  return {
    position: "absolute",
    inset: 0,
    ...getImageSurfaceMaskStyle(element),
    backgroundColor: fill?.backgroundColor ?? "transparent",
    backgroundImage: fill?.backgroundImage,
    backgroundRepeat: fill?.backgroundRepeat,
    backgroundSize: fill?.backgroundSize,
    backgroundPosition: fill?.backgroundPosition
  };
}
function getCropShapeClipPath(element) {
  if (!pptx$1.isImageLikeElement(element)) {
    return void 0;
  }
  return pptx.getCropShapeClipPath(element.cropShape, element.width, element.height);
}
function getImageTilingStyle(element, nativeSize) {
  return pptx.getImageTilingStyle(element, nativeSize);
}

// src/viewer/utils/geometry-image.ts
function shouldRenderFallbackLabel(element, isTextElement) {
  if (isTextElement) {
    return false;
  }
  if (element.type === "shape" || element.type === "connector") {
    return false;
  }
  if (element.type === "picture" || element.type === "image") {
    return false;
  }
  if (element.type === "table") {
    return false;
  }
  if (element.type === "media") {
    return false;
  }
  if (element.type === "contentPart") {
    return false;
  }
  if (element.type === "model3d") {
    return false;
  }
  if (element.type === "ole") {
    const previewData = element.previewImageData ?? element.previewImage;
    return !previewData;
  }
  return element.type === "chart" || element.type === "smartArt" || element.type === "unknown";
}
function buildTrimFragment(element) {
  const start = element.trimStartMs;
  if (start === void 0 || start <= 0) {
    return "";
  }
  return `#t=${(start / 1e3).toFixed(3)}`;
}
function useMediaMetadataExtraction(mediaRef, element) {
  const [metadata, setMetadata] = React8.useState(element.metadata);
  React8.useEffect(() => {
    const el = mediaRef.current;
    if (!el) {
      return;
    }
    if (element.metadata?.duration !== void 0) {
      setMetadata(element.metadata);
      return;
    }
    const extract = () => {
      if (!Number.isFinite(el.duration) || el.duration === 0) {
        return;
      }
      const meta = {
        duration: el.duration
      };
      if (el instanceof HTMLVideoElement) {
        if (el.videoWidth > 0) {
          meta.videoWidth = el.videoWidth;
        }
        if (el.videoHeight > 0) {
          meta.videoHeight = el.videoHeight;
        }
      }
      const sourceEl = el.querySelector("source");
      if (sourceEl?.type) {
        meta.codecInfo = sourceEl.type;
      }
      element.metadata = meta;
      setMetadata(meta);
    };
    el.addEventListener("loadedmetadata", extract);
    if (el.readyState >= 1) {
      extract();
    }
    return () => {
      el.removeEventListener("loadedmetadata", extract);
    };
  }, [mediaRef, element]);
  return metadata;
}
function CaptionTrackRenderer({
  captionTracks
}) {
  return /* @__PURE__ */ jsxRuntime.jsx(jsxRuntime.Fragment, { children: captionTracks.map((track) => {
    const trackSrc = pptx.captionTrackSrc(track);
    if (!trackSrc) {
      return null;
    }
    return /* @__PURE__ */ jsxRuntime.jsx(
      "track",
      {
        kind: track.kind,
        label: track.label,
        srcLang: track.language,
        src: trackSrc,
        default: track.isDefault
      },
      track.id
    );
  }) });
}
function VideoWithMetadata({
  element,
  mediaRef,
  onPlay,
  dataUrl,
  trimFragment,
  mediaMimeType,
  posterUrl,
  shouldLoop,
  shouldAutoPlay,
  isFullScreen,
  isPresentationMode,
  showTransport
}) {
  useMediaMetadataExtraction(mediaRef, element);
  const captionTracks = element.captionTracks ?? [];
  return /* @__PURE__ */ jsxRuntime.jsxs(
    "video",
    {
      ref: mediaRef,
      className: "w-full h-full pointer-events-auto",
      style: isFullScreen ? { objectFit: "cover" } : { ...pptx.getImageFitStyle(element), clipPath: pptx.mediaArtworkClipPath(element) },
      controls: showTransport,
      preload: "metadata",
      playsInline: true,
      autoPlay: shouldAutoPlay,
      muted: shouldAutoPlay && !isPresentationMode,
      poster: posterUrl,
      loop: shouldLoop,
      onPlay,
      crossOrigin: captionTracks.length > 0 ? "anonymous" : void 0,
      children: [
        /* @__PURE__ */ jsxRuntime.jsx("source", { src: `${dataUrl}${trimFragment}`, type: mediaMimeType || "video/mp4" }),
        captionTracks.length > 0 && /* @__PURE__ */ jsxRuntime.jsx(CaptionTrackRenderer, { captionTracks })
      ]
    }
  );
}
function AudioWithMetadata({
  element,
  mediaRef,
  onPlay,
  dataUrl,
  trimFragment,
  mediaMimeType,
  shouldLoop,
  shouldAutoPlay,
  showTransport
}) {
  useMediaMetadataExtraction(mediaRef, element);
  return /* @__PURE__ */ jsxRuntime.jsx("div", { className: "w-full h-full flex items-center justify-center p-2 pointer-events-auto", children: /* @__PURE__ */ jsxRuntime.jsx(
    "audio",
    {
      ref: mediaRef,
      className: "w-full",
      controls: showTransport,
      preload: "metadata",
      autoPlay: shouldAutoPlay,
      loop: shouldLoop,
      onPlay,
      children: /* @__PURE__ */ jsxRuntime.jsx("source", { src: `${dataUrl}${trimFragment}`, type: mediaMimeType || "audio/mpeg" })
    }
  ) });
}
function useMediaControlBar(mediaRef, enabled, selected) {
  const { t } = useTranslation();
  const barRef = React8.useRef(null);
  const selectedRef = React8.useRef(selected);
  selectedRef.current = selected;
  React8.useEffect(() => {
    const media = mediaRef.current;
    if (!enabled || !media) {
      return void 0;
    }
    const host = media.closest("[data-pptx-element]") ?? media.parentElement ?? void 0;
    if (!host) {
      return void 0;
    }
    const bar = pptx.attachMediaControlBar(host, media, { t, selected: selectedRef.current });
    barRef.current = bar;
    return () => {
      bar.dispose();
      barRef.current = null;
    };
  }, [mediaRef, enabled, t]);
  React8.useEffect(() => {
    barRef.current?.setSelected(selected);
  }, [selected]);
}
function PresentationMediaController({
  element,
  isPresentationMode,
  shouldAutoPlay,
  resolvedDataUrl,
  isFullScreen,
  onPlayStateChange,
  controlBar,
  children
}) {
  const { t } = useTranslation();
  const mediaRef = React8.useRef(null);
  const [isMediaPlaying, setIsMediaPlaying] = React8.useState(false);
  useMediaControlBar(mediaRef, controlBar !== void 0, controlBar?.selected === true);
  const trimStartSec = element.trimStartMs !== void 0 ? element.trimStartMs / 1e3 : 0;
  const hideWhenNotPlaying = isPresentationMode && element.hideWhenNotPlaying === true;
  const { volume: playbackVolume, playbackRate } = pptx.mediaPlaybackAttributes(element);
  React8.useEffect(() => {
    const el = mediaRef.current;
    if (el) {
      el.volume = playbackVolume;
    }
  }, [playbackVolume]);
  React8.useEffect(() => {
    const el = mediaRef.current;
    if (el) {
      el.playbackRate = playbackRate;
    }
  }, [playbackRate]);
  React8.useEffect(() => {
    const el = mediaRef.current;
    if (!el) {
      return;
    }
    const handlePlay = () => {
      setIsMediaPlaying(true);
      onPlayStateChange?.(true);
    };
    const handlePause = () => {
      setIsMediaPlaying(false);
      onPlayStateChange?.(false);
    };
    const handleEnded = () => {
      setIsMediaPlaying(false);
      onPlayStateChange?.(false);
    };
    el.addEventListener("play", handlePlay);
    el.addEventListener("pause", handlePause);
    el.addEventListener("ended", handleEnded);
    return () => {
      el.removeEventListener("play", handlePlay);
      el.removeEventListener("pause", handlePause);
      el.removeEventListener("ended", handleEnded);
    };
  }, [onPlayStateChange]);
  React8.useEffect(() => {
    const el = mediaRef.current;
    if (!el || !isPresentationMode) {
      return;
    }
    return pptx.scheduleMediaTrimAndFade(el, {
      trimStartMs: element.trimStartMs,
      trimEndMs: element.trimEndMs,
      fadeInDuration: element.fadeInDuration,
      fadeOutDuration: element.fadeOutDuration,
      rewindAfterPlaying: element.rewindAfterPlaying,
      volume: playbackVolume
    });
  }, [
    isPresentationMode,
    element.trimStartMs,
    element.trimEndMs,
    element.fadeInDuration,
    element.fadeOutDuration,
    element.rewindAfterPlaying,
    playbackVolume
  ]);
  React8.useEffect(() => {
    if (!isPresentationMode || !shouldAutoPlay) {
      return;
    }
    if (element.playAcrossSlides && element.mediaType === "audio") {
      const dataUrl = element.mediaData ?? resolvedDataUrl;
      if (pptx.registerCrossSlideAudio(element, dataUrl)) {
        return;
      }
    }
    const el = mediaRef.current;
    if (!el) {
      return;
    }
    const timer = window.setTimeout(() => {
      if (trimStartSec > 0) {
        el.currentTime = trimStartSec;
      }
      void el.play().catch(() => {
      });
    }, 100);
    return () => window.clearTimeout(timer);
  }, [isPresentationMode, shouldAutoPlay, element, resolvedDataUrl, trimStartSec]);
  const wrapperStyle = hideWhenNotPlaying ? {
    opacity: isMediaPlaying ? 1 : 0,
    transition: "opacity 0.3s ease",
    pointerEvents: isMediaPlaying ? "auto" : "none"
  } : {};
  const handleStopFullScreen = React8.useCallback(() => {
    const el = mediaRef.current;
    if (el && !el.paused) {
      el.pause();
    }
  }, []);
  const noopOnPlay = React8.useCallback(() => {
  }, []);
  return /* @__PURE__ */ jsxRuntime.jsxs("div", { className: "w-full h-full", style: wrapperStyle, children: [
    children({ mediaRef, onPlay: noopOnPlay, isMediaPlaying }),
    pptx.shouldShowMediaFullscreenStopButton({
      fullScreen: isFullScreen,
      presenting: isPresentationMode,
      playing: isMediaPlaying
    }) && /* @__PURE__ */ jsxRuntime.jsx(
      "button",
      {
        type: "button",
        className: "absolute bottom-3 right-3 z-30 rounded-full bg-black/50 hover:bg-black/70 text-white/80 hover:text-white p-2 transition-colors pointer-events-auto",
        onClick: handleStopFullScreen,
        "aria-label": t("pptx.media.stopFullscreenAria"),
        children: /* @__PURE__ */ jsxRuntime.jsx("svg", { width: "18", height: "18", viewBox: "0 0 24 24", fill: "currentColor", stroke: "none", children: /* @__PURE__ */ jsxRuntime.jsx("rect", { x: "6", y: "6", width: "12", height: "12", rx: "1" }) })
      }
    )
  ] });
}
function label(key) {
  return key === void 0 ? void 0 : i18n.translationsEn[key];
}
function FallbackIcon({
  paths,
  size,
  className
}) {
  if (paths.length === 0) {
    return null;
  }
  return /* @__PURE__ */ jsxRuntime.jsx(
    "svg",
    {
      width: size,
      height: size,
      viewBox: "0 0 24 24",
      fill: "none",
      stroke: "currentColor",
      strokeWidth: "1.5",
      className,
      children: paths.map((d) => /* @__PURE__ */ jsxRuntime.jsx("path", { d }, d))
    }
  );
}
function Badge({
  visual,
  element
}) {
  if (visual.badge === "none") {
    return null;
  }
  const isMissing = visual.badge === "missing";
  return /* @__PURE__ */ jsxRuntime.jsxs(
    "div",
    {
      className: `absolute inset-0 flex flex-col items-center justify-center ${isMissing ? "gap-1" : ""}`,
      ...{ [pptx.MEDIA_CHROME_ATTRIBUTE]: visual.badge },
      children: [
        /* @__PURE__ */ jsxRuntime.jsx(
          FallbackIcon,
          {
            paths: pptx.mediaFallbackIcon(visual, element.mediaType),
            size: isMissing ? 32 : 48,
            className: isMissing ? "text-white/60" : "text-white/80 drop-shadow-md"
          }
        ),
        isMissing && /* @__PURE__ */ jsxRuntime.jsx("span", { className: "text-[10px] text-white/60", children: label(pptx.mediaFallbackLabelKey(visual, element.mediaType)) })
      ]
    }
  );
}
function Placeholder({
  visual,
  element
}) {
  if (visual.placeholder === "none") {
    return null;
  }
  const isMissing = visual.placeholder === "missing";
  return /* @__PURE__ */ jsxRuntime.jsxs(
    "div",
    {
      className: `w-full h-full flex flex-col items-center justify-center gap-1 pointer-events-none rounded ${isMissing ? "bg-black/30 border border-dashed border-white/20" : element.mediaType === "audio" ? "bg-black/10" : "bg-black/20"}`,
      ...{ [pptx.MEDIA_CHROME_ATTRIBUTE]: visual.placeholder },
      children: [
        /* @__PURE__ */ jsxRuntime.jsx(
          FallbackIcon,
          {
            paths: pptx.mediaFallbackIcon(visual, element.mediaType),
            size: isMissing ? 36 : element.mediaType === "audio" ? 24 : 32,
            className: isMissing ? "text-white/50" : "text-white/70"
          }
        ),
        /* @__PURE__ */ jsxRuntime.jsx("span", { className: `text-[10px] ${isMissing ? "text-white/50" : "text-white/70"}`, children: label(pptx.mediaFallbackLabelKey(visual, element.mediaType)) })
      ]
    }
  );
}
function renderMediaFallback({
  element,
  posterUrl,
  surface
}) {
  const visual = pptx.mediaFallbackVisual(surface, {
    hasPoster: Boolean(posterUrl),
    missing: element.mediaMissing === true
  });
  if (visual.poster && posterUrl) {
    return /* @__PURE__ */ jsxRuntime.jsxs("div", { className: "w-full h-full relative pointer-events-none", children: [
      /* @__PURE__ */ jsxRuntime.jsx(
        "img",
        {
          src: posterUrl,
          alt: visual.dimPoster ? i18n.translationsEn["pptx.media.posterAlt"] : i18n.translationsEn["pptx.media.videoPosterAlt"],
          className: `w-full h-full${visual.dimPoster ? " opacity-50" : ""}`,
          style: { ...pptx.getImageFitStyle(element), clipPath: pptx.mediaArtworkClipPath(element) },
          draggable: false
        }
      ),
      /* @__PURE__ */ jsxRuntime.jsx(Badge, { visual, element })
    ] });
  }
  return /* @__PURE__ */ jsxRuntime.jsx(Placeholder, { visual, element });
}
function renderMediaElement(element, mediaDataUrls, options) {
  if (element.type !== "media") {
    return /* @__PURE__ */ jsxRuntime.jsx("div", { className: "w-full h-full flex items-center justify-center text-[11px] text-white/80 pointer-events-none", children: i18n.translationsEn["pptx.media.title"] });
  }
  const mediaType = element.mediaType;
  const mediaMimeType = element.mediaMimeType;
  const dataUrl = pptx.mediaElementSrc(element, mediaDataUrls);
  const trimFragment = buildTrimFragment(element);
  const posterUrl = pptx.safeImageSrc(element.posterFrameData);
  const shouldLoop = pptx.mediaPlaybackAttributes(element).loop;
  const shouldAutoPlay = options?.autoPlay === true || element.autoPlay === true;
  const isFullScreen = options?.fullScreen === true;
  const isPresentationMode = options?.isPresentationMode === true;
  const showTransport = options?.showTransport ?? !isPresentationMode;
  const surface = {
    presenting: isPresentationMode,
    preview: options?.preview === true
  };
  if (element.mediaMissing) {
    return renderMediaFallback({ element, posterUrl, surface });
  }
  if (mediaType === "video") {
    const onlineVideo = pptx.getOnlineVideoEmbed(element);
    if (onlineVideo) {
      return /* @__PURE__ */ jsxRuntime.jsx(
        "iframe",
        {
          src: onlineVideo.embedUrl,
          title: i18n.translationsEn["pptx.media.onlineVideoTitle"],
          style: { clipPath: pptx.mediaArtworkClipPath(element) },
          className: "w-full h-full border-0 pointer-events-auto",
          allow: pptx.ONLINE_VIDEO_IFRAME_ALLOW,
          allowFullScreen: true,
          sandbox: pptx.ONLINE_VIDEO_IFRAME_SANDBOX
        }
      );
    }
    if (dataUrl) {
      return /* @__PURE__ */ jsxRuntime.jsx(
        PresentationMediaController,
        {
          element,
          isPresentationMode,
          shouldAutoPlay,
          resolvedDataUrl: dataUrl,
          isFullScreen,
          onPlayStateChange: options?.onPlayStateChange,
          controlBar: options?.controlBar,
          children: ({ mediaRef, onPlay }) => /* @__PURE__ */ jsxRuntime.jsx(
            VideoWithMetadata,
            {
              element,
              mediaRef,
              onPlay,
              dataUrl,
              trimFragment,
              mediaMimeType,
              posterUrl,
              shouldLoop,
              shouldAutoPlay,
              isFullScreen,
              isPresentationMode,
              showTransport
            }
          )
        }
      );
    }
    return renderMediaFallback({ element, posterUrl, surface });
  }
  if (mediaType === "audio") {
    if (dataUrl) {
      return /* @__PURE__ */ jsxRuntime.jsx(
        PresentationMediaController,
        {
          element,
          isPresentationMode,
          shouldAutoPlay,
          resolvedDataUrl: dataUrl,
          isFullScreen: false,
          onPlayStateChange: options?.onPlayStateChange,
          controlBar: options?.controlBar,
          children: ({ mediaRef, onPlay }) => /* @__PURE__ */ jsxRuntime.jsx(
            AudioWithMetadata,
            {
              element,
              mediaRef,
              onPlay,
              dataUrl,
              trimFragment,
              mediaMimeType,
              shouldLoop,
              shouldAutoPlay,
              showTransport
            }
          )
        }
      );
    }
    return renderMediaFallback({ element, posterUrl, surface });
  }
  if (surface.presenting || surface.preview) {
    return null;
  }
  return /* @__PURE__ */ jsxRuntime.jsx("div", { className: "w-full h-full flex items-center justify-center text-[11px] text-white/80 pointer-events-none", children: i18n.translationsEn["pptx.media.title"] });
}
function getTextStyleForElement(element, fallbackColor) {
  return pptx.buildTextBlockStyle(element, { fallbackColor });
}
function getTextLayoutStyle(element) {
  if (!pptx$1.hasTextProperties(element)) {
    return {};
  }
  const writingMode = pptx.toCssWritingMode(element.textStyle?.textDirection);
  const textOrientation = pptx.toCssTextOrientation(element.textStyle?.textDirection);
  const verticalDirection = pptx.toCssVerticalDirection(element.textStyle?.textDirection);
  const textWrapNone = element.textStyle?.textWrap === "none";
  const shapeAutoFitTextBox = element.textStyle?.autoFitMode === "shrink" && (element.type === "text" || element.locks?.txBox === true);
  const hasParagraphIndents = pptx$1.hasTextProperties(element) && element.paragraphIndents && element.paragraphIndents.length > 0;
  const paragraphMarginLeft = element.textStyle?.paragraphMarginLeft;
  const paragraphIndent = element.textStyle?.paragraphIndent;
  const marginLeft = !hasParagraphIndents && typeof paragraphMarginLeft === "number" && paragraphMarginLeft !== 0 ? paragraphMarginLeft : void 0;
  const textIndent = !hasParagraphIndents && typeof paragraphIndent === "number" && paragraphIndent !== 0 ? paragraphIndent : void 0;
  const bodyTop = element.textStyle?.bodyInsetTop ?? DEFAULT_BODY_INSET_TB_PX;
  const bodyBottom = element.textStyle?.bodyInsetBottom ?? DEFAULT_BODY_INSET_TB_PX;
  const bodyLayoutStyle = pptx.buildTextBodyLayoutStyle(element);
  return {
    ...bodyLayoutStyle,
    // Body inset only. Paragraph spacing (spcBef/spcAft) is applied
    // per-paragraph by the paragraph renderer, not collapsed here.
    paddingTop: bodyTop,
    paddingBottom: bodyBottom,
    writingMode,
    textOrientation,
    direction: verticalDirection ?? bodyLayoutStyle.direction,
    marginLeft: marginLeft ?? bodyLayoutStyle.marginLeft,
    textIndent,
    ...shapeAutoFitTextBox ? {
      width: textWrapNone ? "max-content" : "100%",
      minWidth: "100%",
      height: "max-content",
      minHeight: "100%",
      whiteSpace: "pre-wrap",
      wordBreak: textWrapNone ? "normal" : "break-word",
      overflow: "visible"
    } : {},
    // `pre`, not `nowrap`, which also collapses runs of spaces (shared rule).
    ...textWrapNone ? {
      whiteSpace: "pre",
      overflow: "visible"
    } : {}
  };
}
function buildTextBody3DSceneStyle(textStyle, elementSize) {
  return pptx.buildTextBody3DSceneStyle(textStyle, elementSize);
}

// src/viewer/utils/text-warp-css.tsx
function getTextWarpStyle(textStyle) {
  const preset = textStyle?.textWarpPreset;
  if (!preset || preset === "textNoShape" || preset === "textPlain") {
    return void 0;
  }
  switch (preset) {
    // Arch shapes
    case "textArchUp":
    case "textArchUpPour":
      return {
        transform: "perspective(400px) rotateX(-12deg)",
        transformOrigin: "center bottom"
      };
    case "textArchDown":
    case "textArchDownPour":
      return {
        transform: "perspective(400px) rotateX(12deg)",
        transformOrigin: "center top"
      };
    // Button shapes (concave/convex)
    case "textButton":
    case "textButtonPour":
      return {
        transform: "perspective(500px) rotateX(8deg)",
        transformOrigin: "center top"
      };
    // Chevron / arrow
    case "textChevron":
    case "textChevronInverted":
      return {
        transform: "perspective(600px) rotateY(6deg)",
        transformOrigin: "center center"
      };
    // Circle
    case "textCircle":
    case "textCirclePour":
      return {
        transform: "perspective(350px) rotateX(-5deg) rotateY(5deg)",
        borderRadius: "50%"
      };
    // Slant
    case "textSlantUp":
      return {
        transform: "perspective(500px) rotateY(8deg) skewY(-4deg)",
        transformOrigin: "left center"
      };
    case "textSlantDown":
      return {
        transform: "perspective(500px) rotateY(-8deg) skewY(4deg)",
        transformOrigin: "right center"
      };
    // Fade
    case "textFadeUp":
      return {
        transform: "perspective(400px) rotateX(-10deg)",
        transformOrigin: "center bottom"
      };
    case "textFadeDown":
      return {
        transform: "perspective(400px) rotateX(10deg)",
        transformOrigin: "center top"
      };
    case "textFadeLeft":
      return {
        transform: "perspective(400px) rotateY(10deg)",
        transformOrigin: "right center"
      };
    case "textFadeRight":
      return {
        transform: "perspective(400px) rotateY(-10deg)",
        transformOrigin: "left center"
      };
    // Inflate / Deflate
    case "textInflate":
    case "textInflateBottom":
    case "textInflateTop":
      return {
        transform: "scaleY(1.15) scaleX(1.05)",
        transformOrigin: "center center"
      };
    case "textDeflate":
    case "textDeflateBottom":
    case "textDeflateTop":
      return {
        transform: "scaleY(0.88) scaleX(0.95)",
        transformOrigin: "center center"
      };
    // Wave
    case "textWave1":
    case "textWave2":
    case "textWave4":
      return {
        transform: "perspective(600px) rotateX(-3deg) skewX(3deg)",
        transformOrigin: "center center"
      };
    case "textDoubleWave1":
      return {
        transform: "perspective(600px) rotateX(-2deg) skewX(4deg)",
        transformOrigin: "center center"
      };
    // Triangle / Trapezoid
    case "textTriangle":
    case "textTriangleInverted":
      return {
        transform: "perspective(500px) rotateX(-6deg)",
        transformOrigin: "center bottom"
      };
    // Ring
    case "textRingInside":
    case "textRingOutside":
      return {
        transform: "perspective(350px) rotateX(-4deg) rotateY(4deg)",
        transformOrigin: "center center"
      };
    // Can
    case "textCanUp":
    case "textCanDown":
      return {
        transform: "perspective(400px) rotateX(-6deg)",
        transformOrigin: "center center"
      };
    // Cascade
    case "textCascadeUp":
      return {
        transform: "skewY(-8deg)",
        transformOrigin: "left top"
      };
    case "textCascadeDown":
      return {
        transform: "skewY(8deg)",
        transformOrigin: "left top"
      };
    // Curve
    case "textCurveUp":
      return {
        transform: "perspective(500px) rotateX(-8deg)",
        transformOrigin: "center bottom"
      };
    case "textCurveDown":
      return {
        transform: "perspective(500px) rotateX(8deg)",
        transformOrigin: "center top"
      };
    // Inflate/Deflate compound variants
    case "textDeflateInflate":
      return {
        transform: "scaleY(0.92) scaleX(1.04)",
        transformOrigin: "center center"
      };
    case "textDeflateInflateDeflate":
      return {
        transform: "scaleY(0.85) scaleX(1.06)",
        transformOrigin: "center center"
      };
    // Stop / Octagon
    case "textStop":
      return {
        transform: "scaleX(0.9) scaleY(0.9)",
        transformOrigin: "center center"
      };
    default:
      return void 0;
  }
}
function buildAnimStyle(state) {
  if (!state) {
    return void 0;
  }
  const style = {};
  if (state.visible === false) {
    style.visibility = "hidden";
  }
  if (state.cssAnimation) {
    style.animation = state.cssAnimation;
  }
  return Object.keys(style).length > 0 ? style : void 0;
}
function wrapWithTextBuildAnimation(elementId, paraIndex, renderedSegments, paraRuns, subElementAnimStates, renderPiece) {
  if (!subElementAnimStates || subElementAnimStates.size === 0) {
    return renderedSegments;
  }
  const paraKey = `${elementId}${pptx.TEXT_BUILD_ID_SEP}p${paraIndex}`;
  const paraState = subElementAnimStates.get(paraKey);
  if (paraState) {
    const style = buildAnimStyle(paraState);
    return /* @__PURE__ */ jsxRuntime.jsx("span", { "data-anim-id": paraKey, style: { display: "inline", ...style }, children: renderedSegments }, paraKey);
  }
  const spec = pptx.buildTextBuildSpec(
    elementId,
    paraIndex,
    paraRuns.map((run) => ({ text: run.text, style: run })),
    subElementAnimStates
  );
  if (!spec?.spans) {
    return renderedSegments;
  }
  return spec.spans.map((span, index) => {
    const content = span.style && renderPiece ? renderPiece(span.style, span.text, String(index)) : span.text;
    if (!span.animId) {
      return /* @__PURE__ */ jsxRuntime.jsx(React8__default.default.Fragment, { children: content }, `ws-${index}`);
    }
    return /* @__PURE__ */ jsxRuntime.jsx(
      "span",
      {
        "data-anim-id": span.animId,
        style: pptx.textBuildSpanStyle(span),
        children: content
      },
      span.animId
    );
  });
}
function renderUnderlineWords(text, isUnderlineWords, wordDecoration, metric, keyPrefix, inner) {
  if (!isUnderlineWords || !text) {
    return inner(text, keyPrefix, metric);
  }
  const pieces = pptx.splitWordsForUnderline(text);
  if (pieces.length === 0) {
    return inner(text, keyPrefix, metric);
  }
  const gapMetric = metric ? {
    ...metric,
    nestedStyle: metric.nestedStyle ? pptx.stripUnderlineDecoration(metric.nestedStyle) : void 0
  } : void 0;
  return pieces.map((piece, i) => {
    const key = `${keyPrefix}-u${i}`;
    const following = pptx.followingText(pieces, i, metric?.following);
    if (!piece.underline) {
      return /* @__PURE__ */ jsxRuntime.jsx(React8__default.default.Fragment, { children: inner(piece.text, key, gapMetric && { ...gapMetric, following }) }, key);
    }
    return /* @__PURE__ */ jsxRuntime.jsx("span", { style: wordDecoration, children: inner(piece.text, key, metric && { ...metric, following }) }, key);
  });
}
function makeSegmentPieceRenderer(needsScriptFonts, scriptFonts, baseFontFamily, isUnderlineWords, wordDecoration, metric) {
  return (text, key, following) => renderUnderlineWords(
    text,
    isUnderlineWords,
    wordDecoration,
    metric && { ...metric, following },
    key,
    (subText, subKey, subMetric) => renderMetricPieces(
      subText,
      subMetric,
      subKey,
      (pieceText, pieceKey) => renderScriptAwareText(
        pieceText,
        needsScriptFonts,
        scriptFonts,
        baseFontFamily,
        pieceKey,
        subMetric?.nestedStyle
      )
    )
  );
}
function renderTabbedLine(line, ctx, keyPrefix, renderPiece, nestedStyle, underlineWords = false) {
  const [lineLayout] = pptx.buildRunTabLines(
    line,
    ctx,
    nestedStyle,
    void 0,
    underlineWords
  );
  return /* @__PURE__ */ jsxRuntime.jsx("span", { style: { display: "inline-block", whiteSpace: "nowrap" }, children: lineLayout.pieces.map((piece, i) => {
    const key = `${keyPrefix}-tab-${i}`;
    return /* @__PURE__ */ jsxRuntime.jsxs(React8__default.default.Fragment, { children: [
      piece.leaderStyle ? /* @__PURE__ */ jsxRuntime.jsx("span", { "aria-hidden": "true", style: piece.leaderStyle, children: piece.leaderText }) : null,
      piece.words ? piece.words.map((word, w) => /* @__PURE__ */ jsxRuntime.jsx("span", { style: word.style, children: renderPiece(word.text, `${key}-w${w}`) }, `${key}-w${w}`)) : /* @__PURE__ */ jsxRuntime.jsx("span", { style: piece.style, children: renderPiece(piece.text, key) })
    ] }, key);
  }) });
}
function renderEastAsianPieces(text, metric, keyPrefix, inner, baseStyle, following) {
  const parts = pptx.splitEastAsianBreaks(text, metric.eastAsian, metric.font, following);
  if (parts.length === 1 && !parts[0].style) {
    return inner(parts[0].text, keyPrefix);
  }
  return parts.map((part, i) => {
    const key = `${keyPrefix}-e${i}`;
    return part.style ? /* @__PURE__ */ jsxRuntime.jsx("span", { style: { ...baseStyle ?? metric.nestedStyle, ...part.style }, children: inner(part.text, key) }, key) : /* @__PURE__ */ jsxRuntime.jsx(React8__default.default.Fragment, { children: inner(part.text, key) }, key);
  });
}
function renderMetricPieces(text, metric, keyPrefix, inner) {
  if (!metric || !text) {
    return inner(text, keyPrefix);
  }
  if (metric.smallCaps) {
    const parts = pptx.smallCapsTextPieces(
      text,
      metric.font,
      metric.authoredPx,
      metric.smallCaps.baseline,
      true,
      metric.smallCaps.kern
    );
    const strike = metric.smallCaps.strike;
    return parts.map((part, i) => {
      const key = `${keyPrefix}-c${i}`;
      const small = part.smallCapsScale !== void 0;
      const nestedStyle = small ? strike : { ...metric.nestedStyle, ...strike };
      const partMetric = {
        ...metric,
        font: part.font,
        authoredPx: metric.authoredPx * (part.smallCapsScale ?? 1),
        nestedStyle,
        smallCaps: void 0,
        following: i + 1 < parts.length ? parts[i + 1].text : metric.following
      };
      return /* @__PURE__ */ jsxRuntime.jsx(
        "span",
        {
          ...{ [pptx.SMALL_CAPS_PART_ATTRIBUTE]: small ? "small" : "" },
          style: { ...nestedStyle, ...part.style },
          children: renderMetricPieces(part.text, partMetric, key, inner)
        },
        key
      );
    });
  }
  const pieces = pptx.splitRunForMetrics(text, metric.font);
  if (pieces.length <= 1) {
    return renderEastAsianPieces(text, metric, keyPrefix, inner, void 0, metric.following);
  }
  return pieces.map((piece, i) => {
    const key = `${keyPrefix}-w${i}`;
    const style = {
      ...metric.nestedStyle,
      letterSpacing: pptx.pieceLetterSpacing(metric.authoredPx, piece.tracking),
      // Redone in place when a webfont replaces the stand-in it was measured on.
      ...pptx.trackingPendingStyle(metric.font, metric.authoredPx)
    };
    return /* @__PURE__ */ jsxRuntime.jsx("span", { style, children: renderEastAsianPieces(
      piece.text,
      metric,
      key,
      inner,
      style,
      pptx.followingText(pieces, i, metric.following)
    ) }, key);
  });
}
function renderScriptAwareText(text, needsScriptFonts, scriptFonts, baseFontFamily, keyPrefix, nestedStyle) {
  if (!needsScriptFonts || !text) {
    return text;
  }
  const pieces = pptx.splitRunByScriptFont(
    text,
    scriptFonts,
    baseFontFamily,
    nestedStyle
  );
  if (!pieces) {
    return text;
  }
  return pieces.map(
    (piece, i) => piece.style ? /* @__PURE__ */ jsxRuntime.jsx("span", { style: piece.style, children: piece.text }, `${keyPrefix}-r${i}`) : /* @__PURE__ */ jsxRuntime.jsx(React8__default.default.Fragment, { children: piece.text }, `${keyPrefix}-r${i}`)
  );
}
function renderSegmentContent(elementId, segmentIndex, textValue, lines, needsScriptFonts, scriptFonts, baseFontFamily, findHighlights, tabContext, metric, isUnderlineWords = false, wordDecoration) {
  const segHl = findHighlights?.get(segmentIndex);
  const renderLeaf = makeSegmentPieceRenderer(
    needsScriptFonts,
    scriptFonts,
    baseFontFamily,
    isUnderlineWords,
    wordDecoration,
    metric
  );
  if (!segHl || segHl.length === 0) {
    return lines.map((line, lineIndex) => {
      const lineKey = `${elementId}-seg-${segmentIndex}-line-${lineIndex}`;
      return /* @__PURE__ */ jsxRuntime.jsxs(React8__default.default.Fragment, { children: [
        tabContext && line.includes("	") ? renderTabbedLine(
          line,
          tabContext,
          lineKey,
          renderLeaf,
          metric?.nestedStyle,
          isUnderlineWords
        ) : renderLeaf(line, lineKey, lineIndex < lines.length - 1 ? "\n" : metric?.following),
        lineIndex < lines.length - 1 ? /* @__PURE__ */ jsxRuntime.jsx("br", {}) : null
      ] }, lineKey);
    });
  }
  const chunks = pptx.splitTextByFindHighlights(textValue, segHl);
  return chunks.map((chunk, ci) => {
    const chunkKey = `${elementId}-seg-${segmentIndex}-hl-${ci}`;
    return chunk.match ? /* @__PURE__ */ jsxRuntime.jsx(
      "mark",
      {
        "data-pptx-find-match": chunk.match,
        style: {
          ...metric?.nestedStyle,
          ...pptx.findMatchMarkStyle(chunk.match)
        },
        children: renderLeaf(chunk.text, chunkKey, pptx.followingText(chunks, ci, metric?.following))
      },
      chunkKey
    ) : /* @__PURE__ */ jsxRuntime.jsx(React8__default.default.Fragment, { children: renderLeaf(chunk.text, chunkKey, pptx.followingText(chunks, ci, metric?.following)) }, chunkKey);
  });
}
function renderEquationSegment(elementId, segmentIndex, equationXml, equationNumber, fontSize) {
  const mathml = pptx.convertOmmlToMathMl(equationXml);
  const safeMathml = mathml ? pptx.sanitizeMathMl(mathml) : "";
  const equationContent = safeMathml ? /* @__PURE__ */ jsxRuntime.jsx(
    "span",
    {
      className: "inline-block align-middle",
      style: {
        fontFamily: '"Cambria Math", "STIX Two Math", serif'
      },
      dangerouslySetInnerHTML: { __html: safeMathml }
    }
  ) : /* @__PURE__ */ jsxRuntime.jsx("span", { className: "inline-block px-1 py-0.5 rounded text-xs bg-gray-200/20 text-gray-400 italic", children: i18n.translationsEn["pptx.textSegment.equationFallback"] });
  if (equationNumber) {
    return /* @__PURE__ */ jsxRuntime.jsxs(
      "span",
      {
        style: {
          display: "flex",
          justifyContent: "space-between",
          alignItems: "center",
          width: "100%",
          fontSize
        },
        children: [
          /* @__PURE__ */ jsxRuntime.jsxs("span", { style: { visibility: "hidden", whiteSpace: "nowrap" }, children: [
            "(",
            equationNumber,
            ")"
          ] }),
          /* @__PURE__ */ jsxRuntime.jsx("span", { style: { textAlign: "center", flex: 1 }, children: equationContent }),
          /* @__PURE__ */ jsxRuntime.jsxs(
            "span",
            {
              style: {
                whiteSpace: "nowrap",
                fontFamily: '"Cambria Math", "STIX Two Math", serif'
              },
              children: [
                "(",
                equationNumber,
                ")"
              ]
            }
          )
        ]
      },
      `${elementId}-seg-${segmentIndex}`
    );
  }
  return /* @__PURE__ */ jsxRuntime.jsx("span", { style: fontSize ? { fontSize } : void 0, children: equationContent }, `${elementId}-seg-${segmentIndex}`);
}
function renderHyperlink(run, spanNode, key, ctx) {
  const url = run.hyperlink?.url;
  const onHyperlinkClick = ctx.onHyperlinkClick;
  if (!url || !onHyperlinkClick) {
    return spanNode;
  }
  const requireCtrlClick = ctx.requireCtrlClick;
  const displayUrl = url.startsWith("ppaction://") ? url.replace(/^ppaction:\/\//u, "").split("?")[0] : url;
  const follow = (modified) => {
    if (requireCtrlClick && !modified) {
      return false;
    }
    onHyperlinkClick(url);
    return true;
  };
  return /* @__PURE__ */ jsxRuntime.jsxs(
    "span",
    {
      "data-pptx-hyperlink": url,
      "data-pptx-require-ctrl-click": requireCtrlClick ? "" : void 0,
      role: "link",
      tabIndex: 0,
      className: requireCtrlClick ? "group/link relative" : void 0,
      style: { cursor: requireCtrlClick ? void 0 : "pointer", pointerEvents: "auto" },
      title: run.hyperlink?.tooltip,
      onClick: (e) => {
        if (!follow(e.ctrlKey || e.metaKey)) {
          return;
        }
        e.stopPropagation();
        e.preventDefault();
      },
      onKeyDown: (e) => {
        if (e.key !== "Enter" && e.key !== " ") {
          return;
        }
        if (!follow(e.ctrlKey || e.metaKey)) {
          return;
        }
        e.preventDefault();
        e.stopPropagation();
      },
      children: [
        spanNode,
        requireCtrlClick && /* @__PURE__ */ jsxRuntime.jsx("span", { className: "pointer-events-none absolute left-0 top-full z-[9999] mt-1 max-w-64 opacity-0 transition-opacity duration-150 group-hover/link:opacity-100", children: /* @__PURE__ */ jsxRuntime.jsxs("span", { className: "flex flex-col rounded border border-border bg-popover px-2.5 py-1.5 shadow-lg", children: [
          /* @__PURE__ */ jsxRuntime.jsx("span", { className: "truncate text-xs text-foreground", children: displayUrl }),
          /* @__PURE__ */ jsxRuntime.jsx("span", { className: "mt-0.5 text-[10px] text-muted-foreground", children: /* @__PURE__ */ jsxRuntime.jsx(FollowLinkHint, {}) })
        ] }) })
      ]
    },
    `${key}-link`
  );
}
function FollowLinkHint() {
  const { t } = useTranslation();
  return /* @__PURE__ */ jsxRuntime.jsx(jsxRuntime.Fragment, { children: t("pptx.linkTooltip.followLink") });
}
function wrapWithTextReflection(run, key, spanNode, spanStyle, baseContent) {
  if (!run.reflection) {
    return spanNode;
  }
  return /* @__PURE__ */ jsxRuntime.jsxs("span", { style: { position: "relative", display: "inline-block" }, children: [
    spanNode,
    /* @__PURE__ */ jsxRuntime.jsx(
      "span",
      {
        "aria-hidden": "true",
        className: "pptx-react-text-reflection",
        style: run.reflection,
        children: /* @__PURE__ */ jsxRuntime.jsx("span", { style: spanStyle, children: baseContent })
      }
    )
  ] }, `${key}-reflwrap`);
}
var BASELINE_FONT_SCALE = 0.65;
function renderParagraphRun(run, segment, ctx, keySuffix = "") {
  const { element, fallbackColor, findHighlights, onHyperlinkClick } = ctx;
  const segmentIndex = run.segmentIndex ?? 0;
  const key = `${element.id}-seg-${segmentIndex}${keySuffix}`;
  if (run.equation) {
    return renderEquationSegment(
      element.id,
      segmentIndex,
      run.equation.xml,
      run.equation.number,
      typeof run.style.fontSize === "string" ? run.style.fontSize : void 0
    );
  }
  if (run.text === "\n" && !run.hyperlink && !run.ruby && !findHighlights?.get(segmentIndex)) {
    return /* @__PURE__ */ jsxRuntime.jsx("br", { "data-seg-idx": segmentIndex }, key);
  }
  const segmentStyle = segment?.style ?? {};
  const textValue = run.text;
  const lines = textValue.split("\n");
  const resolvedSegmentColor = pptx.textRunColor(
    pptx.normalizeHexColor(
      segmentStyle.color || element.textStyle?.color,
      run.hyperlink ? HYPERLINK_COLOR : fallbackColor
    ),
    segmentStyle.color ? segmentStyle.colorRef?.alpha : element.textStyle?.colorRef?.alpha
  );
  const rawBaseline = typeof segmentStyle.baseline === "number" ? segmentStyle.baseline : 0;
  const baselineFraction = rawBaseline === 0 ? 0 : Math.abs(rawBaseline) >= 1e3 ? rawBaseline / 1e5 : rawBaseline / 100;
  const baselineFontScale = baselineFraction !== 0 ? BASELINE_FONT_SCALE : 1;
  const rawFontSize = segmentStyle.fontSize || element.textStyle?.fontSize || DEFAULT_TEXT_FONT_SIZE;
  const baseFontSize = pptx.scaleFontSizeForAutoFit(
    rawFontSize,
    pptx.resolveAutoFitFontScale(element.textStyle)
  );
  const baselineShift = baselineFraction !== 0 ? `${baselineFraction * baseFontSize}px` : void 0;
  const fontKerning = pptx.resolveFontKerning(segmentStyle.kerning, baseFontSize);
  const scriptFallbackWins = Boolean(
    segmentStyle.scriptFallbackFont && segmentStyle.fontFamilyIsCascadeDefault
  );
  const rawFontFamily = segmentStyle.fontFamily || element.textStyle?.fontFamily;
  const baseFontFamily = scriptFallbackWins ? pptx$1.getSubstituteFontFamily(segmentStyle.scriptFallbackFont) : rawFontFamily ? pptx$1.getSubstituteFontFamily(
    rawFontFamily,
    pptx$1.parsePanoseString(segmentStyle.latinFontPanose ?? element.textStyle?.latinFontPanose)
  ) : DEFAULT_FONT_FAMILY;
  const scriptFonts = pptx.resolveScriptFontSet(segmentStyle, element.textStyle, baseFontFamily);
  const needsScriptFonts = pptx.hasDistinctScriptFonts(scriptFonts);
  const authoredLetterSpacing = pptx.authoredLetterSpacingPx(segmentStyle);
  const metricFont = {
    fontFamily: baseFontFamily,
    fontSizePx: baseFontSize * baselineFontScale,
    bold: Boolean(segmentStyle.bold),
    italic: Boolean(segmentStyle.italic)
  };
  const nestedStyle = pptx.nestedTextDecorationStyle(run.style);
  const metricContext = {
    font: metricFont,
    authoredPx: authoredLetterSpacing,
    nestedStyle,
    // Resolved per run, so a Korean run keeps its Hangul words whole.
    eastAsian: pptx.eastAsianBreaksForRun(ctx.eastAsianBreaks, segmentStyle.language),
    following: ctx.eastAsianFollowing,
    // Shared draws a small-caps run's strike once on the run (`strikeLayer`, a background of
    // `run.style`), or on each part when the font's strikeout metrics are not known.
    smallCaps: segmentStyle.textCaps === "small" ? {
      baseline: segmentStyle.baseline,
      kern: fontKerning === "normal",
      strike: segmentStyle.strikethrough && !run.style.backgroundImage ? {
        textDecoration: "line-through",
        ...segmentStyle.strikeType === "dblStrike" && !segmentStyle.underline ? { textDecorationStyle: "double" } : {}
      } : void 0
    } : void 0
  };
  const spanStyle = { ...run.style };
  spanStyle.color = resolvedSegmentColor;
  spanStyle.fontSize = metricFont.fontSizePx;
  spanStyle.fontFamily = baseFontFamily;
  spanStyle.verticalAlign = baselineShift;
  spanStyle.fontKerning = fontKerning;
  spanStyle.letterSpacing = ctx.textBuildPiece ? run.style.letterSpacing : pptx.pieceLetterSpacing(authoredLetterSpacing, pptx.resolveMetricTrackingPx(textValue, metricFont));
  const hollow = pptx.hollowTextFillStyle(segmentStyle, {
    color: resolvedSegmentColor,
    textStroke: typeof spanStyle.WebkitTextStroke === "string" ? spanStyle.WebkitTextStroke : void 0
  });
  if (hollow) {
    Object.assign(spanStyle, hollow);
  }
  const runRtl = segmentStyle.rtl;
  if (runRtl !== void 0) {
    spanStyle.direction = runRtl ? "rtl" : "ltr";
    spanStyle.unicodeBidi = runRtl !== ctx.paragraphRtl ? "bidi-override" : "embed";
    if (ctx.textBuildPiece && runRtl === true === (ctx.paragraphRtl === true)) {
      spanStyle.unicodeBidi = "normal";
    }
  }
  const isUnderlineWords = pptx.splitsUnderlineIntoWords(segmentStyle);
  const wordDecoration = isUnderlineWords ? nestedStyle ?? run.underlineWordPieces?.find((piece) => piece.style)?.style : void 0;
  if (isUnderlineWords) {
    const stripped = pptx.stripUnderlineDecoration(spanStyle);
    spanStyle.textDecoration = stripped.textDecoration;
    delete spanStyle.textDecorationStyle;
    delete spanStyle.textDecorationThickness;
    delete spanStyle.textUnderlineOffset;
    delete spanStyle.textDecorationColor;
  }
  const baseContent = renderSegmentContent(
    element.id,
    segmentIndex,
    textValue,
    lines,
    needsScriptFonts,
    scriptFonts,
    baseFontFamily,
    findHighlights,
    pptx.buildTabContext(
      element.textStyle?.tabStops,
      element.textStyle?.defaultTabSize,
      baseFontSize,
      baseFontFamily,
      Boolean(segmentStyle.bold),
      Boolean(segmentStyle.italic),
      {
        language: segmentStyle.language,
        rtl: ctx.paragraphRtl === true,
        smallCaps: metricContext.smallCaps
      }
    ),
    ctx.textBuildPiece ? void 0 : metricContext,
    isUnderlineWords,
    wordDecoration
  );
  const editableCaps = ctx.editable && !ctx.textBuildPiece && segmentStyle.textCaps === "small" && !run.ruby && !/[\t\n]/.test(textValue) && !findHighlights?.get(segmentIndex);
  const content = ctx.textBuildPiece && segmentStyle.textCaps === "small" ? pptx.smallCapsTextPieces(textValue, metricFont, 0, segmentStyle.baseline, false).map(
    (part, i) => /* @__PURE__ */ jsxRuntime.jsx(
      "span",
      {
        style: { ...part.style, letterSpacing: void 0 },
        children: part.text
      },
      i
    )
  ) : renderRubyOrText(run, baseContent);
  const spanNode = editableCaps ? /* @__PURE__ */ jsxRuntime.jsx(
    "span",
    {
      "data-seg-idx": segmentIndex,
      style: spanStyle,
      ref: (span) => fillEditableSmallCaps(span, textValue, metricFont, segmentStyle)
    },
    key
  ) : /* @__PURE__ */ jsxRuntime.jsx("span", { "data-seg-idx": segmentIndex, style: spanStyle, children: content }, key);
  const reflectedNode = wrapWithTextReflection(run, key, spanNode, spanStyle, baseContent);
  return run.hyperlink && onHyperlinkClick ? renderHyperlink(run, reflectedNode, key, ctx) : reflectedNode;
}
function fillEditableSmallCaps(span, text, font, segmentStyle) {
  if (!span || span.hasAttribute(pptx.SMALL_CAPS_RUN_ATTRIBUTE)) {
    return;
  }
  pptx.fillEditorSmallCaps(span, text, font, segmentStyle);
}
function renderRubyOrText(run, baseContent) {
  if (!run.ruby) {
    return baseContent;
  }
  return /* @__PURE__ */ jsxRuntime.jsxs("ruby", { children: [
    baseContent,
    /* @__PURE__ */ jsxRuntime.jsx("rp", { children: "(" }),
    /* @__PURE__ */ jsxRuntime.jsx("rt", { style: run.ruby.style, children: run.ruby.text }),
    /* @__PURE__ */ jsxRuntime.jsx("rp", { children: ")" })
  ] });
}
function renderSeededListRun(seed, runs, segments, context) {
  const sourceRun = runs.find((candidate) => candidate.segmentIndex === seed.segmentIndex);
  const segment = sourceRun ? segments[seed.segmentIndex] : { text: seed.text, style: seed.style };
  const resolvedSegment = {
    ...segment,
    style: pptx.withInlineListDecorationDefaults(segment.style, context.element.textStyle)
  };
  const decorationCss = pptx.segmentStyleToCss(
    resolvedSegment,
    pptx.resolveAutoFitFontScale(context.element.textStyle)
  );
  pptx.applyUnderlineVariant(decorationCss, resolvedSegment);
  const run = sourceRun ? { ...sourceRun, style: { ...sourceRun.style, ...pptx.nestedTextDecorationStyle(decorationCss) } } : {
    text: seed.text,
    style: decorationCss,
    segmentIndex: seed.segmentIndex
  };
  const rendered = renderParagraphRun(run, resolvedSegment, context);
  if (!React8__default.default.isValidElement(rendered)) {
    return rendered;
  }
  return React8__default.default.cloneElement(rendered, {
    "data-pptx-list-run": seed.token,
    ...seed.text === "" ? { children: /* @__PURE__ */ jsxRuntime.jsx("br", {}) } : {}
  });
}
function renderTextSegments(element, fallbackColor, emptyFallback, findHighlights, onHyperlinkClick, fieldContext, subElementAnimStates, segmentOverrides, requireCtrlClick, placeholderPrompt, inlineListSeed, editable) {
  if (!pptx$1.hasTextProperties(element)) {
    return emptyFallback || null;
  }
  const segments = segmentOverrides ?? element.textSegments;
  if (!segments || segments.length === 0) {
    if (placeholderPrompt) {
      return /* @__PURE__ */ jsxRuntime.jsx("span", { style: placeholderPrompt.style, children: placeholderPrompt.text });
    }
    return element.text || emptyFallback || "";
  }
  const paragraphs = pptx.buildParagraphs(element, fieldContext, segmentOverrides, {
    preserveTrailingEmpty: inlineListSeed ? true : void 0,
    eastAsianRunPieces: false
  });
  const ctx = {
    element,
    fallbackColor,
    findHighlights,
    onHyperlinkClick,
    requireCtrlClick,
    editable: editable === true || inlineListSeed !== void 0
  };
  return paragraphs.map(
    (para, paraIndex) => renderParagraph(
      para,
      paraIndex,
      paragraphs.length,
      segments,
      ctx,
      subElementAnimStates,
      inlineListSeed
    )
  );
}
function joinRunsBySegment(runs) {
  const out = [];
  for (const run of runs) {
    const last = out[out.length - 1];
    if (last && run.segmentIndex !== void 0 && last.segmentIndex === run.segmentIndex && !last.equation && !run.equation) {
      last.text += run.text;
      continue;
    }
    out.push({ ...run });
  }
  return out;
}
function renderParagraph(para, paraIndex, paraCount, segments, ctx, subElementAnimStates, inlineListSeed) {
  const element = ctx.element;
  const runCtx = {
    ...ctx,
    paragraphRtl: para.rtl,
    eastAsianBreaks: para.eastAsianBreaks
  };
  const runs = joinRunsBySegment(para.runs);
  const listParagraph = inlineListSeed?.paragraphs[paraIndex];
  const renderedRuns = listParagraph ? listParagraph.runs.map((run) => renderSeededListRun(run, runs, segments, runCtx)) : runs.map(
    (run, i) => renderParagraphRun(run, segments[run.segmentIndex ?? -1], {
      ...runCtx,
      eastAsianFollowing: para.eastAsianBreaks ? pptx.followingText(runs, i) : void 0
    })
  );
  const paraStyle = {
    // `text-align`, BiDi `direction` / `unicode-bidi` and the kinsoku
    // line-break rules, resolved by shared from this paragraph's own `a:pPr`.
    ...para.paragraphStyle
  };
  if (para.strutFontSizePx !== void 0) {
    paraStyle.fontSize = para.strutFontSizePx;
  }
  if (para.spaceBeforePx !== void 0) {
    paraStyle.marginTop = para.spaceBeforePx;
  }
  if (para.spaceAfterPx !== void 0) {
    paraStyle.marginBottom = para.spaceAfterPx;
  }
  if (para.lineHeight !== void 0) {
    paraStyle.lineHeight = para.lineHeight;
  }
  if (para.marginLeftPx !== void 0) {
    if (para.rtl === true) {
      paraStyle.marginRight = para.marginLeftPx;
    } else {
      paraStyle.marginLeft = para.marginLeftPx;
    }
  }
  if (para.textIndentPx !== void 0) {
    paraStyle.textIndent = para.textIndentPx;
  }
  const marker = renderBulletMarker(para, paraIndex, element.id);
  const wrappedContent = wrapWithTextBuildAnimation(
    element.id,
    paraIndex,
    renderedRuns,
    para.runs,
    subElementAnimStates,
    // A staged build splits the paragraph but must not flatten it: each piece
    // is re-rendered through the SAME run renderer, so it keeps its run's
    // font, size, colour and decoration while it animates.
    (run, text, pieceKey) => renderParagraphRun(
      { ...run, text },
      segments[run.segmentIndex ?? -1],
      { ...runCtx, textBuildPiece: true },
      `-build-${pieceKey}`
    )
  );
  const needsWrapper = Boolean(listParagraph) || Object.keys(paraStyle).length > 0 || marker !== null;
  if (!needsWrapper) {
    return /* @__PURE__ */ jsxRuntime.jsxs(React8__default.default.Fragment, { children: [
      wrappedContent,
      paraIndex < paraCount - 1 ? /* @__PURE__ */ jsxRuntime.jsx("br", {}) : null
    ] }, `${element.id}-para-${paraIndex}`);
  }
  return /* @__PURE__ */ jsxRuntime.jsxs(
    "div",
    {
      style: paraStyle,
      "data-pptx-list-paragraph": listParagraph?.token,
      children: [
        marker,
        para.isEmpty && !listParagraph ? /* @__PURE__ */ jsxRuntime.jsx("br", {}) : wrappedContent
      ]
    },
    `${element.id}-para-${paraIndex}`
  );
}
function renderBulletMarker(para, paraIndex, elementId) {
  const picture = para.bulletPicture;
  if (picture?.src) {
    return /* @__PURE__ */ jsxRuntime.jsx(
      "img",
      {
        "data-pptx-bullet-marker": true,
        contentEditable: false,
        src: picture.src,
        alt: picture.accessibleLabel,
        draggable: false,
        style: {
          width: picture.sizePx,
          height: picture.sizePx,
          display: "inline-block",
          verticalAlign: "middle",
          marginInlineEnd: 4,
          objectFit: "contain"
        }
      },
      `${elementId}-para-${paraIndex}-bullet-img`
    );
  }
  if (para.bulletMarker === void 0) {
    return null;
  }
  return /* @__PURE__ */ jsxRuntime.jsx(
    "span",
    {
      className: "pptx-bullet",
      "data-pptx-bullet-marker": true,
      contentEditable: false,
      style: para.bulletStyle,
      "aria-label": picture?.accessibleLabel,
      children: para.bulletMarker
    },
    `${elementId}-para-${paraIndex}-bullet`
  );
}
function getDuotoneColors(element) {
  if (!pptx$1.isImageLikeElement(element)) {
    return void 0;
  }
  return element.imageEffects?.duotone;
}
function buildLineShadowCss(element) {
  if (!pptx$1.hasShapeProperties(element)) {
    return void 0;
  }
  const ss = element.shapeStyle;
  if (!ss?.lineShadowColor || ss.lineShadowColor === "transparent") {
    return void 0;
  }
  const offsetX = typeof ss.lineShadowOffsetX === "number" ? ss.lineShadowOffsetX : 2;
  const offsetY = typeof ss.lineShadowOffsetY === "number" ? ss.lineShadowOffsetY : 2;
  const blur = typeof ss.lineShadowBlur === "number" ? Math.max(0, ss.lineShadowBlur) : 4;
  const opacity = typeof ss.lineShadowOpacity === "number" ? Math.max(0, Math.min(1, ss.lineShadowOpacity)) : 0.35;
  return `${Math.round(offsetX)}px ${Math.round(offsetY)}px ${Math.round(blur)}px ${pptx.colorWithOpacity(
    pptx.normalizeHexColor(ss.lineShadowColor, "#000000"),
    opacity
  )}`;
}
function buildLineGlowFilter(element) {
  if (!pptx$1.hasShapeProperties(element)) {
    return void 0;
  }
  const ss = element.shapeStyle;
  if (!ss?.lineGlowColor || ss.lineGlowColor === "transparent" || !ss.lineGlowRadius) {
    return void 0;
  }
  const glowOpacity = typeof ss.lineGlowOpacity === "number" ? ss.lineGlowOpacity : 0.75;
  const glowRad = Math.round(Math.max(0, ss.lineGlowRadius));
  const glowCol = pptx.colorWithOpacity(pptx.normalizeHexColor(ss.lineGlowColor, "#ffff00"), glowOpacity);
  return `drop-shadow(0 0 ${glowRad}px ${glowCol})`;
}
function hasDagDuotoneEffect(element) {
  if (!pptx$1.hasShapeProperties(element)) {
    return false;
  }
  return Boolean(element.shapeStyle?.dagDuotone);
}
function renderDagDuotoneSvgFilter(elementId, color1, color2) {
  const filterId = pptx.getDuotoneFilterId(elementId);
  const c1 = pptx.hexToRgbUnit(color1);
  const c2 = pptx.hexToRgbUnit(color2);
  const grayscaleMatrix = [
    0.2126,
    0.7152,
    0.0722,
    0,
    0,
    0.2126,
    0.7152,
    0.0722,
    0,
    0,
    0.2126,
    0.7152,
    0.0722,
    0,
    0,
    0,
    0,
    0,
    1,
    0
  ].join(" ");
  return /* @__PURE__ */ jsxRuntime.jsx(
    "svg",
    {
      width: 0,
      height: 0,
      style: { position: "absolute", overflow: "hidden" },
      "aria-hidden": "true",
      children: /* @__PURE__ */ jsxRuntime.jsx("defs", { children: /* @__PURE__ */ jsxRuntime.jsxs("filter", { id: filterId, colorInterpolationFilters: "sRGB", children: [
        /* @__PURE__ */ jsxRuntime.jsx("feColorMatrix", { type: "matrix", values: grayscaleMatrix }),
        /* @__PURE__ */ jsxRuntime.jsxs("feComponentTransfer", { children: [
          /* @__PURE__ */ jsxRuntime.jsx("feFuncR", { type: "linear", slope: c2.r - c1.r, intercept: c1.r }),
          /* @__PURE__ */ jsxRuntime.jsx("feFuncG", { type: "linear", slope: c2.g - c1.g, intercept: c1.g }),
          /* @__PURE__ */ jsxRuntime.jsx("feFuncB", { type: "linear", slope: c2.b - c1.b, intercept: c1.b })
        ] })
      ] }) })
    }
  );
}
function build3DExtrusionData(shape3d, scene3d, fillColor, elementWidth, elementHeight) {
  return pptx.build3DExtrusionData(
    shape3d,
    scene3d,
    fillColor,
    elementWidth,
    elementHeight
  );
}
function apply3dEffects(base, scene3d, shape3d, fillColorFallback, elementSize, elementId) {
  pptx.apply3dEffects(
    base,
    scene3d,
    shape3d,
    fillColorFallback,
    elementSize,
    elementId
  );
}

// src/viewer/utils/shape-visual-style.ts
function rendersCustomVectorPath(element) {
  return (element.type === "shape" || element.type === "image" || element.type === "picture") && Boolean(element.pathData) && typeof element.pathWidth === "number" && element.pathWidth > 0 && typeof element.pathHeight === "number" && element.pathHeight > 0;
}
function rendersWedgeCalloutVector(element) {
  return element.type === "shape" && pptx.isWedgeCalloutPresetShape(element.shapeType);
}
function getShapeVisualStyle(element, _hasFill, fillColor, _strokeWidth, _strokeColor, animatesFill, animatesStroke, parentGroupFill) {
  const frame = pptx.getFrameEffectStyle(element);
  if (frame) {
    return { ...frame };
  }
  if (!pptx$1.hasShapeProperties(element)) {
    return {};
  }
  const ss = element.shapeStyle;
  const fill = animatesFill ? void 0 : pptx.getComputedFillStyle(element, parentGroupFill);
  const fx = pptx.getComputedEffectStyle(element);
  const stroke = pptx.getComputedStrokeStyle(element);
  const base = {
    // A gradient fill REPLACES the solid fill, it does not sit on top of it;
    // the whole precedence lives in shared's `getComputedFillStyle`.
    backgroundColor: fill?.backgroundColor ?? "transparent",
    backgroundImage: fill?.backgroundImage,
    backgroundRepeat: fill?.backgroundRepeat,
    backgroundSize: fill?.backgroundSize,
    backgroundPosition: fill?.backgroundPosition,
    // The container always carries `box-sizing: border-box`, so the default
    // `background-origin: padding-box` would size the paint 2px smaller than
    // the shape and make a gradient tile wrap, painting a 1px sliver of its
    // opposite end along the edge. Paint from the border box instead.
    backgroundOrigin: "border-box",
    boxShadow: fx.boxShadow,
    // Reflection is no longer a single CSS property (`-webkit-box-reflect`
    // never worked in Firefox): `ElementRenderer` renders a mirrored sibling
    // node instead, using shared's `getReflectionWrapperStyle` directly (see
    // `ReflectionOverlay`).
    filter: fx.filter,
    opacity: fx.opacity,
    // Only proxy the DAG blend onto the whole element for the blend-only case:
    // with an overlay colour, `ShapeEffectOverlay` paints a separate blended
    // tint layer (shared decides which, and returns only one of the two).
    mixBlendMode: fx.mixBlendMode,
    // An unstroked element must occupy EXACTLY its authored box, so the
    // selection/hover affordance is an `outline` (see `ElementRenderer`) and
    // the border collapses to 0 rather than to a transparent 1px.
    // On screen the painted width never drops under one device pixel (shared
    // `device-pixel-stroke`); an unstroked element keeps a plain `0`.
    borderWidth: stroke.borderWidth > 0 ? stroke.cssBorderWidth : 0,
    borderColor: animatesStroke ? void 0 : stroke.borderColor,
    borderStyle: stroke.borderStyle,
    // Inherited SVG presentation properties: written on the container so the
    // freeform `<path>` and the stroke overlay both pick them up.
    strokeLinejoin: stroke.strokeLinejoin,
    strokeMiterlimit: stroke.strokeMiterlimit,
    strokeLinecap: stroke.strokeLinecap
  };
  Object.assign(
    base,
    pptx.getAnimationColorBaseStyle(element, {
      animatesFill,
      animatesStroke,
      parentGroupFill
    })
  );
  if (element.type === "image" || element.type === "picture") {
    base.borderWidth = 0;
    base.borderColor = void 0;
    base.borderStyle = void 0;
  }
  apply3dEffects(
    base,
    ss?.scene3d,
    ss?.shape3d,
    ss?.fillColor ?? fillColor,
    {
      width: element.width,
      height: element.height
    },
    element.id
  );
  if (rendersCustomVectorPath(element) || rendersWedgeCalloutVector(element) || pptx.isStrokeOnlyPresetElement(element)) {
    base.backgroundColor = "transparent";
    base.backgroundImage = void 0;
    base.borderWidth = void 0;
    base.borderColor = void 0;
    base.borderStyle = void 0;
  }
  if (animatesFill) {
    base.backgroundColor = void 0;
    base.backgroundImage = void 0;
  }
  if (rendersWedgeCalloutVector(element)) {
    return base;
  }
  const geometry = pptx.resolveShapeGeometry(element);
  switch (geometry.kind) {
    case "bare":
      return { backgroundColor: "transparent", borderWidth: 0, borderStyle: "none" };
    case "strokeOnly":
      return { ...base, backgroundColor: "transparent", backgroundImage: void 0 };
    case "borderRadius":
      return { ...base, borderRadius: geometry.radius };
    case "clipPath":
      return { ...base, clipPath: geometry.clipPath };
    case "lineEdge":
      return {
        ...base,
        backgroundColor: "transparent",
        borderWidth: 0,
        borderTopWidth: pptx.screenBorderWidth(geometry.strokeWidth),
        borderTopColor: stroke.borderColor,
        borderTopStyle: stroke.borderStyle ?? "solid"
      };
    default:
      return base;
  }
}
function getConnectorPathGeometry(element) {
  return pptx$1.getConnectorPathGeometry(element);
}
function renderConnectorMarker(markerId, arrowType, color, arrowWidth, arrowLength) {
  if (!arrowType || arrowType === "none") {
    return null;
  }
  const shape = pptx.markerPath(arrowType, arrowWidth, arrowLength);
  return /* @__PURE__ */ jsxRuntime.jsx(
    "marker",
    {
      id: markerId,
      markerWidth: shape.markerWidth,
      markerHeight: shape.markerHeight,
      refX: shape.refX,
      refY: 5,
      orient: "auto-start-reverse",
      viewBox: "0 0 10 10",
      markerUnits: "strokeWidth",
      preserveAspectRatio: "none",
      children: shape.shape === "circle" ? /* @__PURE__ */ jsxRuntime.jsx("circle", { cx: 5, cy: 5, r: 4, fill: color }) : /* @__PURE__ */ jsxRuntime.jsx(
        "path",
        {
          d: shape.d,
          fill: shape.strokeOnly ? "none" : color,
          stroke: shape.strokeOnly ? color : void 0
        }
      )
    }
  );
}
function renderSvgGradientDefs(gradient) {
  if (!gradient) {
    return null;
  }
  if (gradient.kind === "rectPath") {
    return /* @__PURE__ */ jsxRuntime.jsx("defs", { children: /* @__PURE__ */ jsxRuntime.jsx(
      "pattern",
      {
        id: gradient.id,
        patternUnits: "objectBoundingBox",
        patternContentUnits: "objectBoundingBox",
        width: 1,
        height: 1,
        children: /* @__PURE__ */ jsxRuntime.jsx("image", { href: gradient.href, x: 0, y: 0, width: 1, height: 1, preserveAspectRatio: "none" })
      }
    ) });
  }
  const stops = gradient.stops.map((stop, index) => /* @__PURE__ */ jsxRuntime.jsx(
    "stop",
    {
      offset: stop.offset,
      stopColor: stop.color,
      stopOpacity: typeof stop.opacity === "number" ? stop.opacity : void 0
    },
    index
  ));
  return /* @__PURE__ */ jsxRuntime.jsx("defs", { children: gradient.kind === "radial" ? /* @__PURE__ */ jsxRuntime.jsx("radialGradient", { id: gradient.id, cx: gradient.cx, cy: gradient.cy, r: gradient.r, children: stops }) : /* @__PURE__ */ jsxRuntime.jsx(
    "linearGradient",
    {
      id: gradient.id,
      x1: gradient.x1,
      y1: gradient.y1,
      x2: gradient.x2,
      y2: gradient.y2,
      children: stops
    }
  ) });
}
function joinStyle(shapeStyle) {
  const lineJoin = shapeStyle?.lineJoin === "bevel" ? "bevel" : shapeStyle?.lineJoin === "miter" ? "miter" : "round";
  const miterLimit = lineJoin === "miter" && typeof shapeStyle?.miterLimit === "number" ? Math.max(shapeStyle.miterLimit / 1e5, 1) : void 0;
  return { lineJoin, miterLimit };
}
function strokeContext(shapeStyle, strokePaint, strokeWidth, dashArray) {
  const { lineJoin, miterLimit } = joinStyle(shapeStyle);
  return {
    strokePaint,
    strokeWidth,
    dashArray,
    lineCap: pptx.svgLineCap(shapeStyle?.lineCap, dashArray !== void 0),
    lineJoin,
    miterLimit,
    offsets: pptx.getCompoundLineOffsets(shapeStyle?.compoundLine, strokeWidth),
    widths: pptx.getCompoundLineWidths(shapeStyle?.compoundLine, strokeWidth)
  };
}
function strokeStrands(d, keyBase, ctx) {
  const strokeD = ctx.dashArray === void 0 ? d : pptx.dashStartPathData(d);
  return ctx.offsets.map((offset, idx) => /* @__PURE__ */ jsxRuntime.jsx(
    "path",
    {
      d: strokeD,
      fill: "none",
      stroke: ctx.strokePaint,
      strokeWidth: Math.max(ctx.widths[idx] ?? ctx.strokeWidth, 1),
      strokeDasharray: ctx.dashArray,
      strokeLinecap: ctx.lineCap,
      strokeLinejoin: ctx.lineJoin,
      strokeMiterlimit: ctx.miterLimit,
      vectorEffect: "non-scaling-stroke",
      style: {
        // Never under one device pixel on screen (shared `device-pixel-stroke`).
        strokeWidth: pptx.screenBorderWidth(Math.max(ctx.widths[idx] ?? ctx.strokeWidth, 1)),
        transform: offset !== 0 ? `translate(0, ${offset}px)` : void 0
      }
    },
    `${keyBase}-s${idx}`
  ));
}
function renderCustomGeometryVector(pathData, pathWidth, pathHeight, structuredPaths, shapeStyle, hasFill, fillColor, fillOpacity, strokePaint, strokeWidth, dashArray, animatesFill = false, gradient) {
  const ctx = strokeContext(shapeStyle, strokePaint, strokeWidth, dashArray);
  const subpaths = structuredPaths && structuredPaths.length > 0 ? pptx$1.customGeometryPathsToSvgSubpaths(structuredPaths, pathWidth, pathHeight) : void 0;
  const needsPerSubpath = subpaths !== void 0 && subpaths.some((sp) => sp.fillMode && sp.fillMode !== "norm" || sp.stroke === false);
  const gradientPaint = gradient ? pptx.svgGradientFillRef(gradient) : void 0;
  const nodes = [];
  if (subpaths && needsPerSubpath) {
    const paints = pptx.buildSubpathPaints(subpaths, hasFill, fillColor, fillOpacity);
    paints.forEach((paint, idx) => {
      if (paint.fill !== "none") {
        const mode = subpaths[idx]?.fillMode;
        const useGradient = gradientPaint && (mode === void 0 || mode === "norm");
        nodes.push(
          /* @__PURE__ */ jsxRuntime.jsx(
            "path",
            {
              d: paint.d,
              fill: animatesFill ? "inherit" : useGradient ? gradientPaint : paint.fill,
              stroke: "none",
              vectorEffect: "non-scaling-stroke"
            },
            `f${idx}`
          )
        );
      }
      if (paint.stroked && strokeWidth > 0) {
        nodes.push(...strokeStrands(paint.d, `p${idx}`, ctx));
      }
    });
  } else {
    if (hasFill) {
      nodes.push(
        /* @__PURE__ */ jsxRuntime.jsx(
          "path",
          {
            d: pathData,
            fill: animatesFill ? "inherit" : gradientPaint ?? pptx.colorWithOpacity(fillColor, fillOpacity),
            stroke: "none",
            vectorEffect: "non-scaling-stroke"
          },
          "fill"
        )
      );
    }
    if (strokeWidth > 0) {
      nodes.push(...strokeStrands(pathData, "agg", ctx));
    }
  }
  return /* @__PURE__ */ jsxRuntime.jsxs(
    "svg",
    {
      "data-pptx-custom-geometry": "",
      viewBox: `0 0 ${pathWidth} ${pathHeight}`,
      className: "absolute inset-0 w-full h-full pointer-events-none",
      preserveAspectRatio: "none",
      children: [
        animatesFill ? null : renderSvgGradientDefs(gradient),
        nodes
      ]
    }
  );
}
function renderVectorShape(element, hasFill, fillColor, strokeWidth, strokeColor, animatesFill, animatesStroke) {
  if (!pptx$1.hasShapeProperties(element)) {
    return null;
  }
  const normalizedType = (element.shapeType || "").toLowerCase();
  const fillPaint = animatesFill ? "inherit" : pptx.colorWithOpacity(fillColor, element.shapeStyle?.fillOpacity);
  const strokePaint = animatesStroke ? "inherit" : pptx.colorWithOpacity(strokeColor, element.shapeStyle?.strokeOpacity);
  const dashType = pptx.normalizeStrokeDashType(element.shapeStyle?.strokeDash);
  const dashArray = pptx.getSvgStrokeDasharray(
    dashType,
    Math.max(strokeWidth, 1),
    element.shapeStyle?.customDashSegments,
    element.shapeStyle?.lineCap
  );
  if ((element.type === "shape" || element.type === "image" || element.type === "picture") && element.pathData && element.pathWidth && element.pathHeight && element.pathWidth > 0 && element.pathHeight > 0) {
    return renderCustomGeometryVector(
      element.pathData,
      element.pathWidth,
      element.pathHeight,
      element.customGeometryPaths,
      element.shapeStyle,
      hasFill,
      fillColor,
      element.shapeStyle?.fillOpacity,
      strokePaint,
      pptx.isArrowedCustomPath(element) ? 0 : strokeWidth,
      dashArray,
      Boolean(animatesFill),
      // A freeform's `a:gradFill` needs a real SVG paint server: the
      // container's `background-image` is suppressed for custom geometry, so
      // without this the shape fell back to the parser's representative solid
      // and lost every fade (issue #132).
      pptx.buildSvgGradientDef(element.shapeStyle, element.id, {
        width: element.width,
        height: element.height
      })
    );
  }
  if ((element.type === "image" || element.type === "picture") && strokeWidth > 0 && !pptx.buildStrokeOutline(element)) {
    const width = Math.max(element.width, 1);
    const height = Math.max(element.height, 1);
    const geometry = pptx.getPresetShapeVectorGeometry(
      element.shapeType || "rect",
      width,
      height,
      element.shapeAdjustments
    );
    if (geometry) {
      return /* @__PURE__ */ jsxRuntime.jsx(
        "svg",
        {
          viewBox: `${geometry.minX} ${geometry.minY} ${geometry.viewWidth} ${geometry.viewHeight}`,
          className: "w-full h-full pointer-events-none",
          preserveAspectRatio: "none",
          children: /* @__PURE__ */ jsxRuntime.jsx(
            "path",
            {
              d: geometry.d,
              fill: "none",
              stroke: strokePaint,
              strokeWidth: strokeWidth * 2,
              strokeDasharray: dashArray,
              vectorEffect: "non-scaling-stroke",
              style: { strokeWidth: `calc(2 * ${pptx.screenStrokeWidth(strokeWidth)})` }
            }
          )
        }
      );
    }
  }
  if (element.type === "shape" && pptx.isWedgeCalloutPresetShape(element.shapeType)) {
    const width = Math.max(element.width, 1);
    const height = Math.max(element.height, 1);
    const geometry = pptx.getPresetShapeVectorGeometry(
      element.shapeType,
      width,
      height,
      element.shapeAdjustments
    );
    if (geometry) {
      const gradient = pptx.buildSvgGradientDef(element.shapeStyle, element.id);
      const gradientPaint = gradient ? pptx.svgGradientFillRef(gradient) : void 0;
      return /* @__PURE__ */ jsxRuntime.jsxs(
        "svg",
        {
          viewBox: `${geometry.minX} ${geometry.minY} ${geometry.viewWidth} ${geometry.viewHeight}`,
          className: "pointer-events-none",
          preserveAspectRatio: "none",
          style: {
            position: "absolute",
            left: geometry.minX,
            top: geometry.minY,
            width: geometry.viewWidth,
            height: geometry.viewHeight,
            overflow: "visible"
          },
          children: [
            animatesFill ? null : renderSvgGradientDefs(gradient),
            /* @__PURE__ */ jsxRuntime.jsx(
              "path",
              {
                d: geometry.d,
                fill: hasFill ? animatesFill ? "inherit" : gradientPaint ?? fillPaint : "none",
                stroke: strokeWidth > 0 ? strokePaint : "none",
                strokeWidth,
                strokeDasharray: dashArray,
                vectorEffect: "non-scaling-stroke",
                style: { strokeWidth: pptx.screenStrokeWidth(strokeWidth) }
              }
            )
          ]
        }
      );
    }
  }
  if (pptx$1.isCalloutShape(normalizedType)) {
    const width = Math.max(element.width, 1);
    const height = Math.max(element.height, 1);
    const geometry = pptx$1.getCalloutLeaderLineGeometry(
      normalizedType,
      width,
      height,
      element.shapeAdjustments
    );
    if (geometry && geometry.points.length >= 2) {
      const leaderPath = pptx$1.buildCalloutLeaderLineSvgPath(geometry);
      const bounds = pptx$1.getCalloutViewBoxBounds(width, height, geometry);
      const lineStroke = Math.max(strokeWidth, 1);
      const offsetLeft = bounds.minX;
      const offsetTop = bounds.minY;
      return /* @__PURE__ */ jsxRuntime.jsxs(
        "svg",
        {
          viewBox: `${bounds.minX} ${bounds.minY} ${bounds.viewWidth} ${bounds.viewHeight}`,
          className: "pointer-events-none",
          preserveAspectRatio: "none",
          style: {
            position: "absolute",
            left: offsetLeft,
            top: offsetTop,
            width: bounds.viewWidth,
            height: bounds.viewHeight,
            overflow: "visible"
          },
          children: [
            geometry.hasAccent && /* @__PURE__ */ jsxRuntime.jsx(
              "line",
              {
                x1: 0,
                y1: 0,
                x2: width,
                y2: 0,
                stroke: strokePaint,
                strokeWidth: lineStroke,
                vectorEffect: "non-scaling-stroke",
                style: { strokeWidth: pptx.screenStrokeWidth(lineStroke) }
              }
            ),
            /* @__PURE__ */ jsxRuntime.jsx(
              "path",
              {
                d: leaderPath,
                fill: "none",
                stroke: strokePaint,
                strokeWidth: lineStroke,
                strokeDasharray: dashArray,
                strokeLinecap: "round",
                strokeLinejoin: "round",
                vectorEffect: "non-scaling-stroke",
                style: { strokeWidth: pptx.screenStrokeWidth(lineStroke) }
              }
            )
          ]
        }
      );
    }
  }
  if (element.type === "connector" || getShapeType(element.shapeType) === "connector" || element.shapeType === "line") {
    const viewWidth = Math.max(element.width, 1);
    const viewHeight = Math.max(element.height, 1);
    const { pathData } = getConnectorPathGeometry(element);
    const markerSeed = pptx.svgIdToken(element.id);
    const startMarkerId = `${markerSeed}-start-arrow`;
    const endMarkerId = `${markerSeed}-end-arrow`;
    const startArrow = element.shapeStyle?.connectorStartArrow;
    const endArrow = element.shapeStyle?.connectorEndArrow;
    const startArrowW = element.shapeStyle?.connectorStartArrowWidth;
    const startArrowL = element.shapeStyle?.connectorStartArrowLength;
    const endArrowW = element.shapeStyle?.connectorEndArrowWidth;
    const endArrowL = element.shapeStyle?.connectorEndArrowLength;
    const compoundLine = element.shapeStyle?.compoundLine;
    const connectorLineCap = pptx.svgLineCap(element.shapeStyle?.lineCap, dashArray !== void 0);
    const hitTargetWidth = Math.max(strokeWidth * 3, 12);
    const offsets = pptx.getCompoundLineOffsets(compoundLine, strokeWidth);
    const widths = pptx.getCompoundLineWidths(compoundLine, strokeWidth);
    const snapTransform = pptx.connectorSnapTransform(
      element,
      !pptx.connectorNeedsPath(element.shapeType),
      offsets.length,
      strokeWidth
    );
    return /* @__PURE__ */ jsxRuntime.jsxs(
      "svg",
      {
        viewBox: `0 0 ${viewWidth} ${viewHeight}`,
        className: "w-full h-full",
        preserveAspectRatio: "none",
        style: { overflow: "visible", pointerEvents: "none" },
        children: [
          /* @__PURE__ */ jsxRuntime.jsxs("defs", { children: [
            renderConnectorMarker(startMarkerId, startArrow, strokePaint, startArrowW, startArrowL),
            renderConnectorMarker(endMarkerId, endArrow, strokePaint, endArrowW, endArrowL)
          ] }),
          /* @__PURE__ */ jsxRuntime.jsx(
            "path",
            {
              d: pathData,
              fill: "none",
              stroke: "transparent",
              strokeWidth: hitTargetWidth,
              strokeLinecap: "round",
              strokeLinejoin: "round",
              style: { pointerEvents: "stroke" }
            }
          ),
          offsets.map((offset, idx) => /* @__PURE__ */ jsxRuntime.jsx(
            "path",
            {
              d: pathData,
              fill: "none",
              stroke: strokePaint,
              strokeWidth: Math.max(widths[idx] ?? strokeWidth, 1),
              strokeDasharray: dashArray,
              strokeLinecap: connectorLineCap,
              strokeLinejoin: "round",
              markerStart: idx === 0 && startArrow && startArrow !== "none" ? `url(#${startMarkerId})` : void 0,
              markerEnd: idx === offsets.length - 1 && endArrow && endArrow !== "none" ? `url(#${endMarkerId})` : void 0,
              vectorEffect: "non-scaling-stroke",
              style: {
                pointerEvents: "none",
                strokeWidth: pptx.connectorStrandScreenWidth(widths, strokeWidth, idx),
                ...offset !== 0 ? { transform: `translate(0, ${offset}px)` } : snapTransform ? { transform: snapTransform } : {}
              }
            },
            idx
          ))
        ]
      }
    );
  }
  return null;
}
function renderTableCellContent(cell, fallbackText, cellCss, defaultFontPt) {
  const blocks = cell ? pptx.cellParagraphBlocks(cell, { cellCss, defaultFontPt }) : void 0;
  if (blocks) {
    return blocks.map((block, index) => /* @__PURE__ */ jsxRuntime.jsx("div", { style: { display: "block", ...block.css }, children: block.runs.map((run, runIndex) => renderRun(run, runIndex, cellCss)) }, `p-${index}`));
  }
  const runs = cell?.textRuns;
  if (!runs || runs.length === 0) {
    return fallbackText || " ";
  }
  return runs.map(
    (run, index) => run.isParagraphBreak ? /* @__PURE__ */ jsxRuntime.jsx("div", { style: { display: "block", height: 0 } }, `p-${index}`) : renderRun(run, index, cellCss)
  );
}
function renderRun(run, index, cellCss) {
  if (run.isLineBreak) {
    return /* @__PURE__ */ jsxRuntime.jsx("br", {}, `br-${index}`);
  }
  return /* @__PURE__ */ jsxRuntime.jsx(
    "span",
    {
      style: { position: "relative", ...pptx.cellRunStyle(run, cellCss) },
      children: pptx.cellRunContent(run, cellCss)?.map((part, i) => /* @__PURE__ */ jsxRuntime.jsx("span", { style: part.style, children: part.text }, i)) ?? run.text
    },
    `r-${index}`
  );
}
function getCellDiagonalBorders(style, tableData, pos, styleCtx) {
  return pptx.getCellDiagonalBorders(style, tableData, pos, {
    tableStyleMap: styleCtx?.tableStyleMap,
    colorScheme: styleCtx?.theme?.colorScheme,
    fontScheme: styleCtx?.theme?.fontScheme,
    formatScheme: styleCtx?.theme?.formatScheme
  });
}
function TableCellDiagonalBorders({
  diag
}) {
  const hasDown = Boolean(diag.diagDownColor && diag.diagDownWidth);
  const hasUp = Boolean(diag.diagUpColor && diag.diagUpWidth);
  if (!hasDown && !hasUp) {
    return null;
  }
  return /* @__PURE__ */ jsxRuntime.jsxs(
    "svg",
    {
      "aria-hidden": "true",
      style: {
        position: "absolute",
        inset: 0,
        width: "100%",
        height: "100%",
        pointerEvents: "none",
        overflow: "visible"
      },
      children: [
        hasDown && /* @__PURE__ */ jsxRuntime.jsx(
          "line",
          {
            x1: "0",
            y1: "0",
            x2: "100%",
            y2: "100%",
            stroke: diag.diagDownColor,
            strokeWidth: diag.diagDownWidth,
            style: { strokeWidth: pptx.screenStrokeWidth(diag.diagDownWidth) }
          }
        ),
        hasUp && /* @__PURE__ */ jsxRuntime.jsx(
          "line",
          {
            x1: "0",
            y1: "100%",
            x2: "100%",
            y2: "0",
            stroke: diag.diagUpColor,
            strokeWidth: diag.diagUpWidth,
            style: { strokeWidth: pptx.screenStrokeWidth(diag.diagUpWidth) }
          }
        )
      ]
    }
  );
}
function TableCellInput({
  cell,
  element,
  row,
  col,
  cellCss,
  caret,
  rtl,
  onEnd
}) {
  const hostRef = React8.useRef(null);
  const onEndRef = React8.useRef(onEnd);
  onEndRef.current = onEnd;
  React8.useEffect(() => {
    const host = hostRef.current;
    if (!host) {
      return;
    }
    const session = pptx.openTableCellTextEditor({
      host,
      segments: pptx.tableCellEditorSegments(cell, element, row, col),
      ...cellCss ? { cellCss } : {},
      ...caret ? { caret } : {},
      rtl: rtl === true,
      onEnd: (end) => onEndRef.current(end)
    });
    return () => session.destroy();
  }, []);
  return /* @__PURE__ */ jsxRuntime.jsx(
    "div",
    {
      ref: hostRef,
      className: "w-full",
      onPointerDown: (e) => e.stopPropagation(),
      onMouseDown: (e) => e.stopPropagation(),
      onClick: (e) => e.stopPropagation(),
      onDoubleClick: (e) => e.stopPropagation()
    }
  );
}
function TableResizeOverlay({
  children,
  columnWidths,
  rtl,
  rows,
  editable,
  onResizeColumns,
  onResizeRow
}) {
  const containerRef = React8.useRef(null);
  const [rowBounds, setRowBounds] = React8.useState([]);
  const [tableHeight, setTableHeight] = React8.useState(0);
  const dragRef = React8.useRef(null);
  const colBoundaries = React8.useMemo(
    () => pptx.computeColumnBoundaries(columnWidths, rtl),
    [columnWidths, rtl]
  );
  const crossings = React8.useMemo(
    () => pptx.computeTableMergeCrossings(rows ?? [], columnWidths.length),
    [rows, columnWidths.length]
  );
  const measureRows = React8.useCallback(() => {
    const container = containerRef.current;
    if (!container) {
      return;
    }
    const table = container.querySelector("table");
    if (!table) {
      return;
    }
    const trs = table.querySelectorAll("tbody > tr");
    const bounds = [];
    let cumHeight = 0;
    trs.forEach((tr, i) => {
      cumHeight += tr.offsetHeight;
      if (i < trs.length - 1) {
        bounds.push(cumHeight);
      }
    });
    setTableHeight(table.offsetHeight);
    setRowBounds((prev) => {
      if (prev.length === bounds.length && prev.every((v, i) => v === bounds[i])) {
        return prev;
      }
      return bounds;
    });
  }, []);
  React8.useLayoutEffect(() => {
    measureRows();
  });
  React8.useEffect(() => {
    const handleMouseMove = (e) => {
      const drag = dragRef.current;
      if (!drag) {
        return;
      }
      e.preventDefault();
      const delta = drag.type === "col" ? e.clientX - drag.startPos : e.clientY - drag.startPos;
      drag.handleEl.style.transform = drag.type === "col" ? `translateX(${delta}px)` : `translateY(${delta}px)`;
    };
    const handleMouseUp = (e) => {
      const drag = dragRef.current;
      if (!drag || !containerRef.current) {
        return;
      }
      const rect = containerRef.current.getBoundingClientRect();
      if (e.clientX !== drag.startPos && drag.type === "col" && drag.initialWidths && onResizeColumns) {
        const deltaProp = (e.clientX - drag.startPos) / rect.width;
        onResizeColumns(pptx.computeResizedColumnWidths(drag.initialWidths, drag.index, deltaProp, rtl));
      } else if (e.clientY !== drag.startPos && drag.type === "row" && onResizeRow) {
        const deltaY = e.clientY - drag.startPos;
        const newHeight = pptx.computeResizedRowHeight(
          drag.initialRowHeight ?? pptx.DEFAULT_ROW_HEIGHT,
          deltaY
        );
        onResizeRow(drag.index, newHeight);
      }
      drag.handleEl.style.transform = "";
      document.body.style.cursor = "";
      document.body.style.userSelect = "";
      document.body.style.setProperty("-webkit-user-select", "");
      dragRef.current = null;
    };
    document.addEventListener("mousemove", handleMouseMove);
    document.addEventListener("mouseup", handleMouseUp);
    return () => {
      document.removeEventListener("mousemove", handleMouseMove);
      document.removeEventListener("mouseup", handleMouseUp);
    };
  }, [onResizeColumns, onResizeRow, rtl]);
  if (!editable) {
    return children;
  }
  const startColDrag = (e, index) => {
    e.preventDefault();
    e.stopPropagation();
    document.body.style.cursor = "col-resize";
    document.body.style.userSelect = "none";
    document.body.style.setProperty("-webkit-user-select", "none");
    dragRef.current = {
      type: "col",
      index,
      startPos: e.clientX,
      handleEl: e.currentTarget.parentElement ?? e.currentTarget,
      initialWidths: [...columnWidths]
    };
  };
  const startRowDrag = (e, index) => {
    e.preventDefault();
    e.stopPropagation();
    const table = containerRef.current?.querySelector("table");
    const tr = table?.querySelectorAll("tbody > tr")[index];
    const actualHeight = tr?.offsetHeight ?? pptx.DEFAULT_ROW_HEIGHT;
    document.body.style.cursor = "row-resize";
    document.body.style.userSelect = "none";
    document.body.style.setProperty("-webkit-user-select", "none");
    dragRef.current = {
      type: "row",
      index,
      startPos: e.clientY,
      handleEl: e.currentTarget.parentElement ?? e.currentTarget,
      initialRowHeight: actualHeight
    };
  };
  return /* @__PURE__ */ jsxRuntime.jsxs("div", { ref: containerRef, className: "relative w-full h-full", children: [
    children,
    colBoundaries.map((leftPct, i) => /* @__PURE__ */ jsxRuntime.jsx(
      "div",
      {
        className: "absolute top-0 bottom-0 w-[6px] z-10 pointer-events-none",
        style: { left: `calc(${leftPct}% - 3px)` },
        children: pptx.columnHandleSegments(crossings.columns[i] ?? [], rowBounds, tableHeight).map(
          ({ top, height }) => /* @__PURE__ */ jsxRuntime.jsx(
            "div",
            {
              className: "absolute left-0 right-0 cursor-col-resize pointer-events-auto group",
              style: { top: `${top}px`, height: tableHeight ? `${height}px` : "100%" },
              onMouseDown: (e) => startColDrag(e, i),
              children: /* @__PURE__ */ jsxRuntime.jsx("div", { className: "w-px h-full mx-auto bg-transparent group-hover:bg-blue-400/60 transition-colors" })
            },
            top
          )
        )
      },
      `col-h-${i}`
    )),
    rowBounds.map((topPx, i) => /* @__PURE__ */ jsxRuntime.jsx(
      "div",
      {
        className: "absolute left-0 right-0 h-[6px] z-10 pointer-events-none",
        style: { top: `${topPx - 3}px` },
        children: pptx.rowHandleSegments(crossings.rows[i] ?? [], columnWidths, rtl).map(
          ({ leftPct, widthPct }) => /* @__PURE__ */ jsxRuntime.jsx(
            "div",
            {
              className: "absolute top-0 bottom-0 cursor-row-resize pointer-events-auto group",
              style: { left: `${leftPct}%`, width: `${widthPct}%` },
              onMouseDown: (e) => startRowDrag(e, i),
              children: /* @__PURE__ */ jsxRuntime.jsx("div", { className: "h-px w-full my-auto bg-transparent group-hover:bg-blue-400/60 transition-colors" })
            },
            leftPct
          )
        )
      },
      `row-h-${i}`
    ))
  ] });
}
function renderTableFromTableData(element, textStyle, options) {
  const tableData = element.tableData;
  const rowCount = tableData.rows.length;
  const columnCount = tableData.columnWidths.length;
  const selectedCell = options?.selectedCell || null;
  const isEditable = Boolean(options?.editable) && pptx.canDrillDown(element);
  const hasCellSelectionHandler = typeof options?.onSelectCell === "function";
  const sharedCtx = {
    tableStyleMap: options?.styleCtx?.tableStyleMap,
    colorScheme: options?.styleCtx?.theme?.colorScheme,
    fontScheme: options?.styleCtx?.theme?.fontScheme,
    formatScheme: options?.styleCtx?.theme?.formatScheme
  };
  const cellCss = (cell, rowIndex, cellIndex) => pptx.tableCellCss(
    tableData,
    cell,
    { rowIndex, cellIndex, rowCount, columnCount },
    sharedCtx,
    textStyle
  );
  const selectionRect = (() => {
    if (!selectedCell?.selectedCells || selectedCell.selectedCells.length < 2) {
      return void 0;
    }
    const first = selectedCell.selectedCells[0];
    const last = selectedCell.selectedCells[selectedCell.selectedCells.length - 1];
    return pptx.computeSelectionRect(first.row, first.col, last.row, last.col, tableData);
  })();
  return /* @__PURE__ */ jsxRuntime.jsx(
    TableResizeOverlay,
    {
      columnWidths: tableData.columnWidths,
      rtl: tableData.rtl,
      rows: tableData.rows,
      editable: isEditable,
      onResizeColumns: options?.onResizeColumns,
      onResizeRow: options?.onResizeRow,
      children: /* @__PURE__ */ jsxRuntime.jsx(
        "div",
        {
          className: cn(
            "w-full h-full overflow-hidden",
            isEditable && hasCellSelectionHandler ? "pointer-events-auto" : "pointer-events-none"
          ),
          children: /* @__PURE__ */ jsxRuntime.jsxs(
            "table",
            {
              className: "w-full h-full border-collapse table-fixed",
              style: {
                fontFamily: pptx.DEFAULT_FONT_FAMILY,
                // `a:tblPr@rtl` mirrors the column order for RTL decks.
                ...pptx.tableContainerCss(tableData)
              },
              children: [
                tableData.columnWidths.length > 0 && /* @__PURE__ */ jsxRuntime.jsx("colgroup", { children: tableData.columnWidths.map((w, ci) => /* @__PURE__ */ jsxRuntime.jsx(
                  "col",
                  {
                    style: { width: `${(w * 100).toFixed(2)}%` }
                  },
                  `${element.id}-col-${ci}`
                )) }),
                /* @__PURE__ */ jsxRuntime.jsx("tbody", { children: tableData.rows.map((row, rowIndex) => /* @__PURE__ */ jsxRuntime.jsx(
                  "tr",
                  {
                    style: row.height ? { height: row.height } : void 0,
                    children: row.cells.map((cell, cellIndex) => {
                      if (cell.hMerge || cell.vMerge) {
                        return null;
                      }
                      const isCellSelected = selectedCell?.rowIndex === rowIndex && selectedCell?.columnIndex === cellIndex;
                      const isInMultiSelection = pptx.isCellInRect(rowIndex, cellIndex, selectionRect);
                      const isCellEditing = isCellSelected && selectedCell?.isEditing;
                      const diag = getCellDiagonalBorders(
                        cell.style,
                        tableData,
                        { rowIndex, cellIndex, rowCount, columnCount },
                        options?.styleCtx
                      );
                      return /* @__PURE__ */ jsxRuntime.jsxs(
                        "td",
                        {
                          className: cn(
                            "px-1 py-0.5 align-top",
                            // No border of its own: a side the deck gives no border renders with
                            // none, as PowerPoint does. Editing keeps a faint grid.
                            isEditable && hasCellSelectionHandler ? "border border-blue-200/70 cursor-cell" : null,
                            isCellSelected ? "ring-1 ring-inset ring-blue-500" : null,
                            isInMultiSelection && !isCellSelected ? "bg-blue-500/15 ring-1 ring-inset ring-blue-400/50" : null
                          ),
                          colSpan: cell.gridSpan && cell.gridSpan > 1 ? cell.gridSpan : void 0,
                          rowSpan: cell.rowSpan && cell.rowSpan > 1 ? cell.rowSpan : void 0,
                          style: {
                            ...cellCss(cell, rowIndex, cellIndex),
                            ...diag ? { position: "relative" } : void 0
                          },
                          onClick: (event) => {
                            if (!isEditable || !hasCellSelectionHandler) {
                              return;
                            }
                            event.stopPropagation();
                            if (event.shiftKey && selectedCell) {
                              const rect = pptx.computeSelectionRect(
                                selectedCell.rowIndex,
                                selectedCell.columnIndex,
                                rowIndex,
                                cellIndex,
                                tableData
                              );
                              options?.onSelectCell?.({
                                rowIndex: selectedCell.rowIndex,
                                columnIndex: selectedCell.columnIndex,
                                selectedCells: pptx.rectToCells(rect)
                              });
                            } else {
                              options?.onSelectCell?.({
                                rowIndex,
                                columnIndex: cellIndex
                              });
                            }
                          },
                          onDoubleClick: (event) => {
                            if (!isEditable || !hasCellSelectionHandler) {
                              return;
                            }
                            event.stopPropagation();
                            options?.onSelectCell?.({
                              rowIndex,
                              columnIndex: cellIndex,
                              isEditing: true
                            });
                          },
                          children: [
                            diag ? /* @__PURE__ */ jsxRuntime.jsx(TableCellDiagonalBorders, { diag }) : null,
                            isCellEditing ? /* @__PURE__ */ jsxRuntime.jsx(
                              TableCellInput,
                              {
                                cell,
                                element,
                                row: rowIndex,
                                col: cellIndex,
                                cellCss: cellCss(cell, rowIndex, cellIndex),
                                caret: selectedCell?.caret,
                                rtl: tableData.rtl === true,
                                onEnd: (end) => {
                                  options?.onCommitCellEdit?.(rowIndex, cellIndex, cell.text ?? "", end);
                                }
                              },
                              `edit-${rowIndex}-${cellIndex}`
                            ) : renderTableCellContent(
                              cell,
                              cell.text || "\xA0",
                              cellCss(cell, rowIndex, cellIndex),
                              tableData.defaultCellFontSize
                            )
                          ]
                        },
                        `${element.id}-cell-${rowIndex}-${cellIndex}`
                      );
                    })
                  },
                  `${element.id}-row-${rowIndex}`
                )) })
              ]
            }
          )
        }
      )
    }
  );
}
function renderTableElement(element, textStyle, options) {
  const tableEl = element;
  if (tableEl.tableData && tableEl.tableData.rows.length > 0) {
    return renderTableFromTableData(tableEl, textStyle, options);
  }
  return /* @__PURE__ */ jsxRuntime.jsx("div", { className: "w-full h-full flex items-center justify-center text-[11px] text-white/80 pointer-events-none", children: i18n.translationsEn["pptx.table.title"] });
}
function renderGradientStops(stops) {
  return stops.map((stop, i) => /* @__PURE__ */ jsxRuntime.jsx("stop", { offset: stop.offset, stopColor: stop.color, stopOpacity: stop.opacity }, i));
}
function partAttrs(part) {
  return part ? pptx.chartPartToAttrs(part) : void 0;
}
function resolveReactPalette(chartData) {
  return pptx.resolveChartPalette(chartData);
}
function buildReactChartViewModel(element) {
  if (element.type !== "chart" || !element.chartData) {
    return pptx.buildChartViewModel(element);
  }
  const palette = resolveReactPalette(element.chartData), themedElement = {
    ...element,
    chartData: { ...element.chartData, colorPalette: palette }
  };
  return pptx.buildChartViewModel(themedElement);
}
function renderPrimitive(prim, key) {
  switch (prim.kind) {
    case "rect": {
      const r = prim;
      return /* @__PURE__ */ jsxRuntime.jsx(
        "rect",
        {
          x: r.x,
          y: r.y,
          width: r.w,
          height: r.h,
          fill: r.fill,
          rx: r.rx ?? 0,
          opacity: r.opacity ?? 1,
          ...partAttrs(r.part),
          children: r.title !== void 0 ? /* @__PURE__ */ jsxRuntime.jsx("title", { children: r.title }) : null
        },
        key
      );
    }
    case "path": {
      const p = prim;
      return /* @__PURE__ */ jsxRuntime.jsx(
        "path",
        {
          d: p.d,
          fill: p.fill,
          stroke: p.stroke ?? "none",
          strokeWidth: p.strokeWidth ?? 0,
          strokeDasharray: p.dashArray,
          fillOpacity: p.opacity ?? 1,
          ...partAttrs(p.part),
          children: p.title !== void 0 ? /* @__PURE__ */ jsxRuntime.jsx("title", { children: p.title }) : null
        },
        key
      );
    }
    case "polyline": {
      const p = prim;
      return /* @__PURE__ */ jsxRuntime.jsx(
        "polyline",
        {
          points: p.points,
          stroke: p.stroke,
          strokeWidth: p.strokeWidth,
          strokeDasharray: p.dashArray,
          fill: p.fill,
          opacity: p.opacity ?? 1,
          ...partAttrs(p.part),
          children: p.title !== void 0 ? /* @__PURE__ */ jsxRuntime.jsx("title", { children: p.title }) : null
        },
        key
      );
    }
    case "circle": {
      const c = prim;
      return /* @__PURE__ */ jsxRuntime.jsx(
        "circle",
        {
          cx: c.cx,
          cy: c.cy,
          r: c.r,
          fill: c.fill,
          stroke: c.stroke,
          strokeWidth: c.strokeWidth,
          opacity: c.opacity ?? 1,
          ...partAttrs(c.part),
          children: c.title !== void 0 ? /* @__PURE__ */ jsxRuntime.jsx("title", { children: c.title }) : null
        },
        key
      );
    }
    case "line": {
      const l = prim;
      return /* @__PURE__ */ jsxRuntime.jsx(
        "line",
        {
          x1: l.x1,
          y1: l.y1,
          x2: l.x2,
          y2: l.y2,
          stroke: l.stroke,
          strokeWidth: l.strokeWidth,
          strokeDasharray: l.dashArray,
          opacity: l.opacity ?? 1,
          transform: l.transform,
          children: l.title !== void 0 ? /* @__PURE__ */ jsxRuntime.jsx("title", { children: l.title }) : null
        },
        key
      );
    }
    case "polygon": {
      const p = prim;
      return /* @__PURE__ */ jsxRuntime.jsx(
        "polygon",
        {
          points: p.points,
          fill: p.fill,
          stroke: p.stroke,
          strokeWidth: p.strokeWidth,
          opacity: p.opacity ?? 1,
          strokeDasharray: p.dashArray,
          transform: p.transform,
          ...partAttrs(p.part),
          children: p.title !== void 0 ? /* @__PURE__ */ jsxRuntime.jsx("title", { children: p.title }) : null
        },
        key
      );
    }
    case "text":
      return renderText(prim, key);
    default:
      return null;
  }
}
function renderText(t, key) {
  return /* @__PURE__ */ jsxRuntime.jsx(
    "text",
    {
      x: t.x,
      y: t.y,
      textAnchor: t.textAnchor,
      fontSize: t.fontSize,
      fill: t.fill,
      fontWeight: t.fontWeight ?? "normal",
      fontStyle: t.fontStyle ?? "normal",
      fontFamily: t.fontFamily,
      dominantBaseline: t.dominantBaseline,
      opacity: t.opacity ?? 1,
      transform: t.transform,
      children: t.text
    },
    key
  );
}
function renderChartViewModel(elementId, vm, preserveAspectRatio = "none", translate) {
  const legendItems = pptx.computeChartLegendLayout(vm, translate);
  return /* @__PURE__ */ jsxRuntime.jsxs(
    "svg",
    {
      className: "w-full h-full pointer-events-none",
      viewBox: `0 0 ${vm.svgWidth} ${vm.svgHeight}`,
      preserveAspectRatio,
      children: [
        vm.defs && vm.defs.length > 0 && /* @__PURE__ */ jsxRuntime.jsx("defs", { children: vm.defs.map(pptx.resolveChartSvgDef).map(
          (def, i) => def.kind === "linearGradient" ? /* @__PURE__ */ jsxRuntime.jsx(
            "linearGradient",
            {
              id: def.id,
              gradientUnits: def.gradientUnits,
              x1: def.x1,
              y1: def.y1,
              x2: def.x2,
              y2: def.y2,
              children: renderGradientStops(def.stops)
            },
            `${elementId}-def-${i}`
          ) : def.kind === "radialGradient" ? /* @__PURE__ */ jsxRuntime.jsx(
            "radialGradient",
            {
              id: def.id,
              cx: def.cx,
              cy: def.cy,
              r: def.r,
              children: renderGradientStops(def.stops)
            },
            `${elementId}-def-${i}`
          ) : /* @__PURE__ */ jsxRuntime.jsx(
            "pattern",
            {
              id: def.id,
              patternUnits: def.patternUnits,
              patternContentUnits: def.patternContentUnits,
              x: def.x,
              y: def.y,
              width: def.width,
              height: def.height,
              children: /* @__PURE__ */ jsxRuntime.jsx(
                "image",
                {
                  href: def.href,
                  x: 0,
                  y: 0,
                  width: def.width,
                  height: def.height,
                  preserveAspectRatio: def.preserveAspectRatio
                }
              )
            },
            `${elementId}-def-${i}`
          )
        ) }),
        vm.areaFill && /* @__PURE__ */ jsxRuntime.jsx(
          "rect",
          {
            x: 0,
            y: 0,
            width: vm.svgWidth,
            height: vm.svgHeight,
            rx: vm.areaRadius,
            fill: vm.areaFill
          }
        ),
        vm.title && /* @__PURE__ */ jsxRuntime.jsx(
          "text",
          {
            x: vm.titleX,
            y: vm.titleY,
            textAnchor: "middle",
            fontSize: vm.titleStyle?.fontSize ?? 12,
            fontWeight: vm.titleStyle?.fontWeight ?? 600,
            fontFamily: vm.titleStyle?.fontFamily,
            fill: vm.titleStyle?.fill ?? "#1e293b",
            "data-chart-part": "title",
            children: vm.titleRunSpans && vm.titleRunSpans.length > 0 ? vm.titleRunSpans.map((run, i) => /* @__PURE__ */ jsxRuntime.jsx(
              "tspan",
              {
                fontSize: run.fontSize,
                fontWeight: run.fontWeight,
                fontStyle: run.fontStyle,
                fontFamily: run.fontFamily,
                fill: run.fill,
                children: run.text
              },
              `${elementId}-title-run-${i}`
            )) : vm.title
          }
        ),
        vm.gridlines.map((gl, i) => /* @__PURE__ */ jsxRuntime.jsx(
          "line",
          {
            x1: gl.x1,
            y1: gl.y1,
            x2: gl.x2,
            y2: gl.y2,
            stroke: gl.stroke,
            strokeWidth: gl.strokeWidth
          },
          `${elementId}-gl-${i}`
        )),
        (vm.secondaryGridlines ?? []).map((gl, i) => /* @__PURE__ */ jsxRuntime.jsx(
          "line",
          {
            x1: gl.x1,
            y1: gl.y1,
            x2: gl.x2,
            y2: gl.y2,
            stroke: gl.stroke,
            strokeWidth: gl.strokeWidth,
            strokeDasharray: gl.dashArray,
            opacity: gl.opacity ?? 1
          },
          `${elementId}-sgl-${i}`
        )),
        vm.axisLabels.map((lbl, i) => renderText(lbl, `${elementId}-al-${i}`)),
        (vm.secondaryAxisLabels ?? []).map((lbl, i) => renderText(lbl, `${elementId}-sal-${i}`)),
        vm.zeroLine && /* @__PURE__ */ jsxRuntime.jsx(
          "line",
          {
            x1: vm.zeroLine.x1,
            y1: vm.zeroLine.y1,
            x2: vm.zeroLine.x2,
            y2: vm.zeroLine.y2,
            stroke: vm.zeroLine.stroke,
            strokeWidth: vm.zeroLine.strokeWidth
          }
        ),
        vm.categoryLabels.map((lbl, i) => renderText(lbl, `${elementId}-cl-${i}`)),
        vm.primitives.map((prim, i) => renderPrimitive(prim, `${elementId}-p-${i}`)),
        vm.dataLabels.map((dl, i) => renderText(dl, `${elementId}-dl-${i}`)),
        legendItems.map((item, i) => /* @__PURE__ */ jsxRuntime.jsxs(
          "g",
          {
            transform: `translate(${item.x.toFixed(1)},${item.y.toFixed(1)})`,
            children: [
              item.lineSwatch ? item.lineSwatch.primitives.map(
                (prim, si) => renderPrimitive(prim, `${elementId}-lg-${i}-sw-${si}`)
              ) : /* @__PURE__ */ jsxRuntime.jsx("rect", { x: 0, y: -7, width: 10, height: 10, rx: 2, fill: item.color }),
              /* @__PURE__ */ jsxRuntime.jsx(
                "text",
                {
                  x: 13,
                  y: 3,
                  fontSize: item.fontSize,
                  fill: item.fill,
                  fontWeight: item.fontWeight,
                  fontStyle: item.fontStyle,
                  fontFamily: item.fontFamily,
                  children: item.label
                }
              )
            ]
          },
          `${elementId}-lg-${i}`
        ))
      ]
    }
  );
}
function renderChartElement(element, translate) {
  if (element.type !== "chart") {
    return /* @__PURE__ */ jsxRuntime.jsx("div", { className: "w-full h-full flex items-center justify-center text-[11px] text-white/80 pointer-events-none", children: i18n.translationsEn["pptx.chart.heading"] });
  }
  const chartData = element.chartData;
  if (!chartData || chartData.series.length === 0) {
    return /* @__PURE__ */ jsxRuntime.jsx("div", { className: "w-full h-full flex items-center justify-center text-[11px] text-white/80 pointer-events-none", children: i18n.translationsEn["pptx.chart.heading"] });
  }
  const kind = pptx.resolveChartKind(chartData.chartType ?? "bar");
  return renderChartViewModel(
    element.id,
    buildReactChartViewModel(element),
    pptx.chartPreserveAspectRatio(kind),
    translate
  );
}
function buildNotesPdf(pages) {
  const images = pages.map((page) => {
    const dataUrl = page.canvas.toDataURL("image/jpeg", 0.92);
    const base64 = dataUrl.split(",")[1] ?? "";
    const raw = atob(base64);
    const bytes2 = new Uint8Array(raw.length);
    for (let i = 0; i < raw.length; i++) {
      bytes2[i] = raw.charCodeAt(i);
    }
    return { bytes: bytes2, w: page.canvas.width, h: page.canvas.height };
  });
  const meta = pages.map((page) => ({
    notes: page.notes,
    slideNumber: page.slideNumber
  }));
  const bytes = pptx.buildNotesPdfBytes(images, meta);
  const blob = new Blob([bytes], { type: "application/pdf" });
  return URL.createObjectURL(blob);
}
function buildPdfFromTiledImageData(pages) {
  const bytes = pptx.buildTiledSlidesPdfBytes(pages);
  const blob = new Blob([bytes], { type: "application/pdf" });
  return URL.createObjectURL(blob);
}
var activePreview = null;
function startPreviewAnimation(elementId, preset, options) {
  stopPreviewAnimation();
  const domEl = document.querySelector(pptx.elementIdSelector(elementId));
  const descriptor = pptx.buildPreviewAnimation(preset, {
    ...options,
    geometry: domEl ? pptx.measurePreviewGeometry(domEl) : void 0
  });
  if (!descriptor) {
    return;
  }
  playDescriptor(elementId, descriptor);
}
function startMotionPathPreview(elementId, path, options) {
  stopPreviewAnimation();
  const domEl = document.querySelector(pptx.elementIdSelector(elementId));
  if (!domEl) {
    return;
  }
  const stage = domEl.offsetParent;
  const descriptor = pptx.buildMotionPathPreview({
    path,
    slideWidth: stage?.offsetWidth || DEFAULT_PREVIEW_SLIDE_WIDTH,
    slideHeight: stage?.offsetHeight || DEFAULT_PREVIEW_SLIDE_HEIGHT,
    durationMs: options?.durationMs,
    delayMs: options?.delayMs,
    timingCurve: options?.timingCurve
  });
  if (!descriptor) {
    return;
  }
  playDescriptor(elementId, descriptor);
}
var DEFAULT_PREVIEW_SLIDE_WIDTH = 1280;
var DEFAULT_PREVIEW_SLIDE_HEIGHT = 720;
function playDescriptor(elementId, descriptor) {
  const domEl = document.querySelector(pptx.elementIdSelector(elementId));
  if (!domEl) {
    return;
  }
  const styleEl = document.createElement("style");
  styleEl.textContent = descriptor.keyframesCss;
  document.head.appendChild(styleEl);
  const originalAnimation = domEl.style.animation;
  const originalVisibility = domEl.style.visibility;
  domEl.style.visibility = "visible";
  domEl.style.animation = descriptor.cssAnimation;
  const timeoutId = setTimeout(() => {
    domEl.style.animation = originalAnimation;
    domEl.style.visibility = originalVisibility;
    styleEl.remove();
    if (activePreview?.elementId === elementId) {
      activePreview = null;
    }
  }, descriptor.durationMs + 100);
  activePreview = {
    elementId,
    timeoutId,
    styleEl,
    originalAnimation,
    originalVisibility
  };
}
function stopPreviewAnimation() {
  if (!activePreview) {
    return;
  }
  clearTimeout(activePreview.timeoutId);
  activePreview.styleEl.remove();
  const domEl = document.querySelector(
    pptx.elementIdSelector(activePreview.elementId)
  );
  if (domEl) {
    domEl.style.animation = activePreview.originalAnimation;
    domEl.style.visibility = activePreview.originalVisibility;
  }
  activePreview = null;
}

Object.defineProperty(exports, "ACTION_BUTTON_PRESETS", {
  enumerable: true,
  get: function () { return pptx.ACTION_BUTTON_PRESETS; }
});
Object.defineProperty(exports, "DEFAULT_COLOR_CHANGE_TOLERANCE", {
  enumerable: true,
  get: function () { return pptx.DEFAULT_COLOR_CHANGE_TOLERANCE; }
});
Object.defineProperty(exports, "INK_REPLAY_KEYFRAMES", {
  enumerable: true,
  get: function () { return pptx.INK_REPLAY_KEYFRAMES; }
});
Object.defineProperty(exports, "MAX_ZOOM_SCALE", {
  enumerable: true,
  get: function () { return pptx.MAX_ZOOM_SCALE; }
});
Object.defineProperty(exports, "MIN_ZOOM_SCALE", {
  enumerable: true,
  get: function () { return pptx.MIN_ZOOM_SCALE; }
});
Object.defineProperty(exports, "SLIDE_TRANSITION_OPTIONS", {
  enumerable: true,
  get: function () { return pptx.SLIDE_TRANSITION_OPTIONS; }
});
Object.defineProperty(exports, "TABLE_STYLE_PRESETS", {
  enumerable: true,
  get: function () { return pptx.TABLE_STYLE_PRESETS; }
});
Object.defineProperty(exports, "applyColorChange", {
  enumerable: true,
  get: function () { return pptx.applyColorChange; }
});
Object.defineProperty(exports, "applyFormatToElement", {
  enumerable: true,
  get: function () { return pptx.applyFormatToElement; }
});
Object.defineProperty(exports, "applyReroutedConnectors", {
  enumerable: true,
  get: function () { return pptx.applyReroutedConnectors; }
});
Object.defineProperty(exports, "buildCacheKey", {
  enumerable: true,
  get: function () { return pptx.buildCacheKey; }
});
Object.defineProperty(exports, "buildContentPartStrokes", {
  enumerable: true,
  get: function () { return pptx.buildContentPartStrokes; }
});
Object.defineProperty(exports, "buildCssGradientFromShapeStyle", {
  enumerable: true,
  get: function () { return pptx.buildCssGradientFromShapeStyle; }
});
Object.defineProperty(exports, "buildInkGroupStrokes", {
  enumerable: true,
  get: function () { return pptx.buildInkGroupStrokes; }
});
Object.defineProperty(exports, "buildSaveSlides", {
  enumerable: true,
  get: function () { return pptx.buildSaveSlides; }
});
Object.defineProperty(exports, "canvasToJpegData", {
  enumerable: true,
  get: function () { return pptx.canvasToJpegData; }
});
Object.defineProperty(exports, "cloneSlide", {
  enumerable: true,
  get: function () { return pptx.cloneSlide; }
});
Object.defineProperty(exports, "cloneTemplateElementsBySlideId", {
  enumerable: true,
  get: function () { return pptx.cloneTemplateElementsBySlideId; }
});
Object.defineProperty(exports, "colorWithOpacity", {
  enumerable: true,
  get: function () { return pptx.colorWithOpacity; }
});
Object.defineProperty(exports, "comparePresentation", {
  enumerable: true,
  get: function () { return pptx.comparePresentation; }
});
Object.defineProperty(exports, "computeHandoutLayout", {
  enumerable: true,
  get: function () { return pptx.computeHandoutLayout; }
});
Object.defineProperty(exports, "copyFormatFromElement", {
  enumerable: true,
  get: function () { return pptx.copyFormatFromElement; }
});
Object.defineProperty(exports, "formatCommentTimestamp", {
  enumerable: true,
  get: function () { return pptx.formatCommentTimestamp; }
});
Object.defineProperty(exports, "generateNoteLineCount", {
  enumerable: true,
  get: function () { return pptx.generateNoteLineCount; }
});
Object.defineProperty(exports, "getAriaLabel", {
  enumerable: true,
  get: function () { return pptx.getAriaLabel; }
});
Object.defineProperty(exports, "getAriaRole", {
  enumerable: true,
  get: function () { return pptx.getAriaRole; }
});
Object.defineProperty(exports, "getAriaRoleDescription", {
  enumerable: true,
  get: function () { return pptx.getAriaRoleDescription; }
});
Object.defineProperty(exports, "getCachedResult", {
  enumerable: true,
  get: function () { return pptx.getCachedResult; }
});
Object.defineProperty(exports, "getCompoundLineOffsets", {
  enumerable: true,
  get: function () { return pptx.getCompoundLineOffsets; }
});
Object.defineProperty(exports, "getCompoundLineWidths", {
  enumerable: true,
  get: function () { return pptx.getCompoundLineWidths; }
});
Object.defineProperty(exports, "getContentPartReplayStyles", {
  enumerable: true,
  get: function () { return pptx.getContentPartReplayStyles; }
});
Object.defineProperty(exports, "getElementLabel", {
  enumerable: true,
  get: function () { return pptx.getElementLabel; }
});
Object.defineProperty(exports, "getElementTransform", {
  enumerable: true,
  get: function () { return pptx.getElementTransform; }
});
Object.defineProperty(exports, "getElementTransformWithoutRotation", {
  enumerable: true,
  get: function () { return pptx.getElementTransformWithoutRotation; }
});
Object.defineProperty(exports, "getImageEffectsFilter", {
  enumerable: true,
  get: function () { return pptx.getImageEffectsFilter; }
});
Object.defineProperty(exports, "getImageEffectsOpacity", {
  enumerable: true,
  get: function () { return pptx.getImageEffectsOpacity; }
});
Object.defineProperty(exports, "getInkReplayStyles", {
  enumerable: true,
  get: function () { return pptx.getInkReplayStyles; }
});
Object.defineProperty(exports, "getPrintableArea", {
  enumerable: true,
  get: function () { return pptx.getPrintableArea; }
});
Object.defineProperty(exports, "getShapeAdjustmentHandleDescriptors", {
  enumerable: true,
  get: function () { return pptx.getShapeAdjustmentHandleDescriptors; }
});
Object.defineProperty(exports, "getSvgStrokeDasharray", {
  enumerable: true,
  get: function () { return pptx.getSvgStrokeDasharray; }
});
Object.defineProperty(exports, "getTextCompensationOrigin", {
  enumerable: true,
  get: function () { return pptx.getTextCompensationOrigin; }
});
Object.defineProperty(exports, "getTextCompensationTransform", {
  enumerable: true,
  get: function () { return pptx.getTextCompensationTransform; }
});
Object.defineProperty(exports, "hasCopyableFormat", {
  enumerable: true,
  get: function () { return pptx.hasCopyableFormat; }
});
Object.defineProperty(exports, "isEditableTextElement", {
  enumerable: true,
  get: function () { return pptx.isEditableTextElement; }
});
Object.defineProperty(exports, "isImageTiled", {
  enumerable: true,
  get: function () { return pptx.isImageTiled; }
});
Object.defineProperty(exports, "isPpactionUrl", {
  enumerable: true,
  get: function () { return pptx.isPpactionUrl; }
});
Object.defineProperty(exports, "isTemplateElementId", {
  enumerable: true,
  get: function () { return pptx.isTemplateElementId; }
});
Object.defineProperty(exports, "isUrlSafe", {
  enumerable: true,
  get: function () { return pptx.isUrlSafe; }
});
Object.defineProperty(exports, "makeCloneId", {
  enumerable: true,
  get: function () { return pptx.makeCloneId; }
});
Object.defineProperty(exports, "mergeCells", {
  enumerable: true,
  get: function () { return pptx.mergeCells; }
});
Object.defineProperty(exports, "normalizeHexColor", {
  enumerable: true,
  get: function () { return pptx.normalizeHexColor; }
});
Object.defineProperty(exports, "normalizeStrokeDashType", {
  enumerable: true,
  get: function () { return pptx.normalizeStrokeDashType; }
});
Object.defineProperty(exports, "openNativeEyeDropper", {
  enumerable: true,
  get: function () { return pptx.openNativeEyeDropper; }
});
Object.defineProperty(exports, "parsePpactionUrl", {
  enumerable: true,
  get: function () { return pptx.parsePpactionUrl; }
});
Object.defineProperty(exports, "partitionTemplateElements", {
  enumerable: true,
  get: function () { return pptx.partitionTemplateElements; }
});
Object.defineProperty(exports, "rerouteConnectorsForMovedElements", {
  enumerable: true,
  get: function () { return pptx.rerouteConnectorsForMovedElements; }
});
Object.defineProperty(exports, "safeOpenUrl", {
  enumerable: true,
  get: function () { return pptx.safeOpenUrl; }
});
Object.defineProperty(exports, "setCachedResult", {
  enumerable: true,
  get: function () { return pptx.setCachedResult; }
});
Object.defineProperty(exports, "splitCell", {
  enumerable: true,
  get: function () { return pptx.splitCell; }
});
Object.defineProperty(exports, "stopAllPersistentAudio", {
  enumerable: true,
  get: function () { return pptx.stopAllPersistentAudio; }
});
Object.defineProperty(exports, "substituteFieldText", {
  enumerable: true,
  get: function () { return pptx.substituteFieldText; }
});
Object.defineProperty(exports, "updateCellTextInRawXml", {
  enumerable: true,
  get: function () { return pptx$1.updateCellTextInRawXml; }
});
Object.defineProperty(exports, "updateMergeAttrsInRawXml", {
  enumerable: true,
  get: function () { return pptx$1.updateMergeAttrsInRawXml; }
});
exports.ANIMATION_PRESET_OPTIONS = ANIMATION_PRESET_OPTIONS;
exports.ARROW_SIZE_OPTIONS = ARROW_SIZE_OPTIONS;
exports.BUILT_IN_ENGLISH = BUILT_IN_ENGLISH;
exports.CONNECTOR_ARROW_OPTIONS = CONNECTOR_ARROW_OPTIONS;
exports.DEFAULT_CANVAS_HEIGHT = DEFAULT_CANVAS_HEIGHT;
exports.DEFAULT_CANVAS_WIDTH = DEFAULT_CANVAS_WIDTH;
exports.DEFAULT_FILL_COLOR = DEFAULT_FILL_COLOR;
exports.DEFAULT_FONT_FAMILY = DEFAULT_FONT_FAMILY;
exports.DEFAULT_SECTION_GROUP_ID = DEFAULT_SECTION_GROUP_ID;
exports.DEFAULT_STROKE_COLOR = DEFAULT_STROKE_COLOR;
exports.DEFAULT_TABLE_COLUMNS = DEFAULT_TABLE_COLUMNS;
exports.DEFAULT_TABLE_ROWS = DEFAULT_TABLE_ROWS;
exports.DEFAULT_TEXT_COLOR = DEFAULT_TEXT_COLOR;
exports.DEFAULT_TEXT_FONT_SIZE = DEFAULT_TEXT_FONT_SIZE;
exports.GRID_SIZE = GRID_SIZE;
exports.MIN_ELEMENT_SIZE = MIN_ELEMENT_SIZE;
exports.PptxI18nContext = PptxI18nContext;
exports.PptxI18nProvider = PptxI18nProvider;
exports.SHAPE_PRESETS = SHAPE_PRESETS;
exports.SHORTCUT_REFERENCE_ITEMS = SHORTCUT_REFERENCE_ITEMS;
exports.SLIDE_NAV_THUMBNAIL_WIDTH = SLIDE_NAV_THUMBNAIL_WIDTH;
exports.UNGROUPED_SECTION_ID = UNGROUPED_SECTION_ID;
exports.ViewerI18nContext = ViewerI18nContext;
exports.ViewerLocaleControlsContext = ViewerLocaleControlsContext;
exports.build3DExtrusionData = build3DExtrusionData;
exports.buildLineGlowFilter = buildLineGlowFilter;
exports.buildLineShadowCss = buildLineShadowCss;
exports.buildNotesPdf = buildNotesPdf;
exports.buildPdfFromTiledImageData = buildPdfFromTiledImageData;
exports.buildReactChartViewModel = buildReactChartViewModel;
exports.buildTextBody3DSceneStyle = buildTextBody3DSceneStyle;
exports.cloneHistorySnapshot = cloneHistorySnapshot;
exports.cn = cn;
exports.getAnimationInitialStyle = getAnimationInitialStyle;
exports.getConnectorPathGeometry = getConnectorPathGeometry;
exports.getCropShapeClipPath = getCropShapeClipPath;
exports.getDuotoneColors = getDuotoneColors;
exports.getImageRenderStyle = getImageRenderStyle;
exports.getImageSurfaceMaskStyle = getImageSurfaceMaskStyle;
exports.getImageSurfaceStyle = getImageSurfaceStyle;
exports.getImageTilingStyle = getImageTilingStyle;
exports.getShapeVisualStyle = getShapeVisualStyle;
exports.getTextLayoutStyle = getTextLayoutStyle;
exports.getTextStyleForElement = getTextStyleForElement;
exports.getTextWarpStyle = getTextWarpStyle;
exports.hasDagDuotoneEffect = hasDagDuotoneEffect;
exports.hostInstanceLanguage = hostInstanceLanguage;
exports.isConnectorOrLineElement = isConnectorOrLineElement;
exports.registerHostI18next = registerHostI18next;
exports.registeredHostI18next = registeredHostI18next;
exports.renderChartElement = renderChartElement;
exports.renderConnectorMarker = renderConnectorMarker;
exports.renderDagDuotoneSvgFilter = renderDagDuotoneSvgFilter;
exports.renderMediaElement = renderMediaElement;
exports.renderTableElement = renderTableElement;
exports.renderTextSegments = renderTextSegments;
exports.renderVectorShape = renderVectorShape;
exports.rendersCustomVectorPath = rendersCustomVectorPath;
exports.rendersWedgeCalloutVector = rendersWedgeCalloutVector;
exports.shouldRenderFallbackLabel = shouldRenderFallbackLabel;
exports.startMotionPathPreview = startMotionPathPreview;
exports.startPreviewAnimation = startPreviewAnimation;
exports.stopPreviewAnimation = stopPreviewAnimation;
exports.useRegisteredHostI18next = useRegisteredHostI18next;
exports.useTranslation = useTranslation;
