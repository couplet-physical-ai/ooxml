'use strict';

// src/pptx/three-view/renderer-host.ts
var MAX_VIEW_PIXELS = 4096;
function createRenderer(three, state) {
  try {
    const renderer = new three.WebGLRenderer({
      antialias: true,
      alpha: true,
      // An antialiased edge resolves to colour x coverage over the
      // transparent clear: premultiplied. Declaring the buffer straight
      // alpha made every edge composite too dark (a #D9D9D9 gridline
      // half-covering a pixel landed at #B6B6B6 on white).
      premultipliedAlpha: true,
      powerPreference: "default"
    });
    renderer.setPixelRatio(1);
    renderer.outputColorSpace = three.SRGBColorSpace;
    renderer.autoClear = false;
    const canvas = renderer.domElement;
    canvas.addEventListener("webglcontextlost", (event) => {
      event.preventDefault();
      state.lost = true;
    });
    canvas.addEventListener("webglcontextrestored", () => {
      state.lost = false;
      for (const view of state.views) {
        state.dirty.add(view);
      }
      schedule(state);
    });
    return renderer;
  } catch {
    return null;
  }
}
function ensureBuffer(state, width, height) {
  const renderer = state.renderer;
  if (!renderer || width <= state.bufferWidth && height <= state.bufferHeight) {
    return;
  }
  state.bufferWidth = Math.min(MAX_VIEW_PIXELS, Math.max(state.bufferWidth, width));
  state.bufferHeight = Math.min(MAX_VIEW_PIXELS, Math.max(state.bufferHeight, height));
  renderer.setSize(state.bufferWidth, state.bufferHeight, false);
}
function drawView(state, view) {
  const renderer = state.renderer;
  if (!renderer) {
    return;
  }
  const size = view.pixelSize();
  const width = Math.max(1, Math.min(MAX_VIEW_PIXELS, Math.round(size.width)));
  const height = Math.max(1, Math.min(MAX_VIEW_PIXELS, Math.round(size.height)));
  ensureBuffer(state, width, height);
  const y = state.bufferHeight - height;
  renderer.setViewport(0, y, width, height);
  renderer.setScissor(0, y, width, height);
  renderer.setScissorTest(true);
  renderer.setClearColor(0, 0);
  renderer.clear(true, true, true);
  view.draw(renderer);
  const target = view.canvas;
  if (target.width !== width || target.height !== height) {
    target.width = width;
    target.height = height;
  }
  const ctx = target.getContext("2d");
  if (!ctx) {
    return;
  }
  ctx.clearRect(0, 0, width, height);
  ctx.drawImage(renderer.domElement, 0, 0, width, height, 0, 0, width, height);
}
function flush(state) {
  state.frame = 0;
  if (state.lost || !state.renderer) {
    return;
  }
  const pending = [...state.dirty];
  state.dirty.clear();
  for (const view of pending) {
    if (!state.views.has(view)) {
      continue;
    }
    if (!view.isVisible()) {
      state.dirty.add(view);
      continue;
    }
    try {
      drawView(state, view);
    } catch (error) {
      console.error("[pptx-three-view] scene render failed", error);
      continue;
    }
    if (view.isAnimating()) {
      state.dirty.add(view);
    }
  }
  const anyVisibleDirty = [...state.dirty].some((v) => v.isVisible());
  if (anyVisibleDirty) {
    schedule(state);
  }
}
function schedule(state) {
  if (state.frame !== 0 || typeof requestAnimationFrame === "undefined") {
    return;
  }
  state.frame = requestAnimationFrame(() => flush(state));
}
var sharedHost = null;
function getThreeRendererHost(three) {
  if (sharedHost) {
    return sharedHost;
  }
  const state = {
    three,
    renderer: null,
    views: /* @__PURE__ */ new Set(),
    dirty: /* @__PURE__ */ new Set(),
    frame: 0,
    lost: false,
    bufferWidth: 0,
    bufferHeight: 0
  };
  state.renderer = createRenderer(three, state);
  const host = {
    available: state.renderer !== null,
    register(view) {
      state.views.add(view);
      state.dirty.add(view);
      schedule(state);
    },
    unregister(view) {
      state.views.delete(view);
      state.dirty.delete(view);
    },
    requestRender(view) {
      if (!state.views.has(view)) {
        return;
      }
      state.dirty.add(view);
      schedule(state);
    },
    flushNow() {
      if (state.frame !== 0 && typeof cancelAnimationFrame !== "undefined") {
        cancelAnimationFrame(state.frame);
      }
      flush(state);
    },
    drawNow(view) {
      if (state.lost || !state.renderer || !state.views.has(view)) {
        return;
      }
      state.dirty.delete(view);
      try {
        drawView(state, view);
      } catch (error) {
        console.error("[pptx-three-view] scene render failed", error);
      }
    }
  };
  sharedHost = host;
  return host;
}

// src/pptx/three-view/view-overflow.ts
var MAX_THREE_VIEW_OVERFLOW = 0.5;
var OVERFLOW_MARGIN = 0.01;
var NO_THREE_VIEW_OVERFLOW = { top: 0, right: 0, bottom: 0, left: 0 };
function side(reach) {
  if (!(reach > 0)) {
    return 0;
  }
  return Math.min(MAX_THREE_VIEW_OVERFLOW, reach + OVERFLOW_MARGIN);
}
function threeViewOverflowFromNdc(points) {
  if (points.length === 0) {
    return NO_THREE_VIEW_OVERFLOW;
  }
  let minX = Infinity;
  let maxX = -Infinity;
  let minY = Infinity;
  let maxY = -Infinity;
  for (const p of points) {
    if (!Number.isFinite(p.x) || !Number.isFinite(p.y)) {
      continue;
    }
    minX = Math.min(minX, p.x);
    maxX = Math.max(maxX, p.x);
    minY = Math.min(minY, p.y);
    maxY = Math.max(maxY, p.y);
  }
  if (minX > maxX) {
    return NO_THREE_VIEW_OVERFLOW;
  }
  return {
    top: side((maxY - 1) / 2),
    right: side((maxX - 1) / 2),
    bottom: side((-1 - minY) / 2),
    left: side((-1 - minX) / 2)
  };
}
function hasThreeViewOverflow(overflow) {
  return Boolean(
    overflow && (overflow.top > 0 || overflow.right > 0 || overflow.bottom > 0 || overflow.left > 0)
  );
}
function threeViewOverflowChanged(a, b) {
  return a.top !== b.top || a.right !== b.right || a.bottom !== b.bottom || a.left !== b.left;
}
function overflowPixelSize(size, overflow) {
  const clamp = (px) => Math.max(1, Math.min(MAX_VIEW_PIXELS, Math.round(px)));
  return {
    width: clamp(size.pixelWidth * (1 + overflow.left + overflow.right)),
    height: clamp(size.pixelHeight * (1 + overflow.top + overflow.bottom))
  };
}
function overflowViewOffset(size, overflow) {
  const fullWidth = Math.max(1, size.pixelWidth);
  const fullHeight = Math.max(1, size.pixelHeight);
  return {
    fullWidth,
    fullHeight,
    x: -overflow.left * fullWidth,
    y: -overflow.top * fullHeight,
    width: fullWidth * (1 + overflow.left + overflow.right),
    height: fullHeight * (1 + overflow.top + overflow.bottom)
  };
}
function overflowCanvasCss(overflow) {
  if (!hasThreeViewOverflow(overflow)) {
    return "";
  }
  const pct = (v) => `${Number((v * 100).toFixed(4))}%`;
  return [
    `left:${pct(-overflow.left)}`,
    `top:${pct(-overflow.top)}`,
    `width:${pct(1 + overflow.left + overflow.right)}`,
    `height:${pct(1 + overflow.top + overflow.bottom)}`
  ].join(";");
}

exports.MAX_THREE_VIEW_OVERFLOW = MAX_THREE_VIEW_OVERFLOW;
exports.MAX_VIEW_PIXELS = MAX_VIEW_PIXELS;
exports.NO_THREE_VIEW_OVERFLOW = NO_THREE_VIEW_OVERFLOW;
exports.getThreeRendererHost = getThreeRendererHost;
exports.hasThreeViewOverflow = hasThreeViewOverflow;
exports.overflowCanvasCss = overflowCanvasCss;
exports.overflowPixelSize = overflowPixelSize;
exports.overflowViewOffset = overflowViewOffset;
exports.threeViewOverflowChanged = threeViewOverflowChanged;
exports.threeViewOverflowFromNdc = threeViewOverflowFromNdc;
