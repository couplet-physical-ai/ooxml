'use strict';

// src/pptx/render/device-pixel-stroke.ts
var DEVICE_PX_VAR = "--pptx-device-px";
var DEVICE_PIXEL_RATIO_VAR = "--pptx-dpr";
function cssPx(width) {
  const rounded = Number(width.toFixed(4));
  return `${rounded > 0 ? rounded : 1e-4}px`;
}
var STEP = `max(var(${DEVICE_PX_VAR}, 0px), 0.001px)`;
function quantizedWidth(widthExpr) {
  return `max(${STEP}, round(${widthExpr}, ${STEP}))`;
}
function screenStrokeWidth(width, minOutsideStage = 0) {
  if (typeof width !== "number" || !Number.isFinite(width) || width <= 0) {
    return "0px";
  }
  const quantized = quantizedWidth(cssPx(width));
  return minOutsideStage > 0 ? `max(${quantized}, ${outsideStageFloor(minOutsideStage)})` : quantized;
}
function outsideStageFloor(min) {
  const dp = `var(${DEVICE_PX_VAR}, 1000px)`;
  const px = cssPx(min);
  return `max(clamp(0px, calc(${dp} - 100px), ${px}), clamp(0px, calc((0.001px - ${dp}) * 1000), ${px}))`;
}
function snappedStrokeShift(coord, width) {
  if (typeof width !== "number" || !Number.isFinite(width) || width <= 0 || !Number.isFinite(coord)) {
    return "0px";
  }
  const at = `${Number(coord.toFixed(4))}px`;
  const full = quantizedWidth(cssPx(width));
  return `calc(round(${at}, ${STEP}) - round(down, calc(${full} / 2), ${STEP}) + ${full} / 2 - ${at})`;
}
function snappedStrokeTransform(axis, x, y, width, size, exact, alongDashed = false) {
  if (typeof width !== "number" || !Number.isFinite(width) || width <= 0) {
    return void 0;
  }
  const ex = exact?.x ?? x;
  const ey = exact?.y ?? y;
  const dx = axis === "h" && !alongDashed ? "0px" : nearEdgeShift(x, ex, width);
  const dy = axis === "v" && !alongDashed ? "0px" : nearEdgeShift(y, ey, width);
  const translate = `translate(${dx}, ${dy})`;
  if (axis !== "box" || !size) {
    return translate;
  }
  const sx = farEdgeScale(ex, exact?.width ?? size.width, size.width, width);
  const sy = farEdgeScale(ey, exact?.height ?? size.height, size.height, width);
  return sx === "1" && sy === "1" ? translate : `${translate} scale(${sx}, ${sy})`;
}
function nearEdgeShift(coord, exact, width) {
  const shift = snappedStrokeShift(exact, width);
  const offset = Number((exact - coord).toFixed(4));
  return offset === 0 ? shift : `calc(${shift} + ${offset}px)`;
}
function farEdgeScale(exact, exactExtent, modelExtent, width) {
  if (!Number.isFinite(exact) || !Number.isFinite(exactExtent) || !Number.isFinite(modelExtent) || modelExtent <= 0) {
    return "1";
  }
  const near = snappedStrokeShift(exact, width);
  const far = snappedStrokeShift(exact + exactExtent, width);
  return `calc((${Number(exactExtent.toFixed(4))}px + ${far} - ${near}) / ${Number(modelExtent.toFixed(4))}px)`;
}
function screenBorderWidth(width) {
  if (typeof width !== "number" || !Number.isFinite(width) || width <= 0) {
    return "0px";
  }
  return `max(${cssPx(width)}, var(${DEVICE_PX_VAR}, 0px))`;
}
function screenBorder(width, style, color) {
  return `${screenBorderWidth(width)} ${style ?? "solid"} ${color}`;
}
var watchedWindows = /* @__PURE__ */ new WeakSet();
function watchDevicePixelRatio(win = typeof window === "undefined" ? void 0 : window) {
  if (!win || watchedWindows.has(win)) {
    return;
  }
  const style = win.document?.documentElement?.style;
  if (!style) {
    return;
  }
  watchedWindows.add(win);
  const publish = () => {
    const ratio = win.devicePixelRatio;
    const safe = typeof ratio === "number" && Number.isFinite(ratio) && ratio > 0 ? ratio : 1;
    style.setProperty(DEVICE_PIXEL_RATIO_VAR, String(safe));
    win.matchMedia?.(`(resolution: ${safe}dppx)`).addEventListener?.("change", publish, {
      once: true
    });
  };
  publish();
}
function deviceStrokeStageStyle(scale) {
  if (!Number.isFinite(scale) || scale <= 0) {
    return {};
  }
  watchDevicePixelRatio();
  return {
    [DEVICE_PX_VAR]: `calc(1px / (${Number(scale.toFixed(6))} * var(${DEVICE_PIXEL_RATIO_VAR}, 1)))`
  };
}
var CARRIER_SELECTOR = `[style*="${DEVICE_PX_VAR}:"]`;
function carriers(root) {
  const nested = [...root.querySelectorAll(CARRIER_SELECTOR)];
  return root.closest(CARRIER_SELECTOR) ? [root, ...nested.filter((el) => el !== root)] : nested;
}
function neutralizeDeviceStrokes(root) {
  for (const el of carriers(root)) {
    el.style?.setProperty(DEVICE_PX_VAR, "0px");
  }
}
function withAuthoredStrokeWidths(root, read) {
  const saved = carriers(root).map((el) => ({
    el,
    hadStyle: el.hasAttribute("style"),
    value: el.style?.getPropertyValue(DEVICE_PX_VAR) ?? "",
    priority: el.style?.getPropertyPriority(DEVICE_PX_VAR) ?? ""
  }));
  for (const { el } of saved) {
    el.style?.setProperty(DEVICE_PX_VAR, "0px");
  }
  try {
    return read();
  } finally {
    for (const { el, hadStyle, value, priority } of saved) {
      if (value) {
        el.style?.setProperty(DEVICE_PX_VAR, value, priority);
      } else {
        el.style?.removeProperty(DEVICE_PX_VAR);
      }
      if (!hadStyle && !el.getAttribute("style")) {
        el.removeAttribute("style");
      }
    }
  }
}

exports.DEVICE_PIXEL_RATIO_VAR = DEVICE_PIXEL_RATIO_VAR;
exports.DEVICE_PX_VAR = DEVICE_PX_VAR;
exports.deviceStrokeStageStyle = deviceStrokeStageStyle;
exports.neutralizeDeviceStrokes = neutralizeDeviceStrokes;
exports.screenBorder = screenBorder;
exports.screenBorderWidth = screenBorderWidth;
exports.screenStrokeWidth = screenStrokeWidth;
exports.snappedStrokeShift = snappedStrokeShift;
exports.snappedStrokeTransform = snappedStrokeTransform;
exports.watchDevicePixelRatio = watchDevicePixelRatio;
exports.withAuthoredStrokeWidths = withAuthoredStrokeWidths;
