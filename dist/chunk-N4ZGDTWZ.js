// src/ink/ink-replay.ts
var SVG_NS = "http://www.w3.org/2000/svg";
function overlayPath(svg, points) {
  let path = svg.ownerDocument.createElementNS(SVG_NS, "path");
  return path.setAttribute("fill", "none"), path.setAttribute("stroke-linecap", "round"), path.setAttribute("stroke-linejoin", "round"), path.setAttribute(
    "d",
    points.map((point, index) => `${index ? "L" : "M"}${point.x} ${point.y}`).join(" ")
  ), svg.append(path), path;
}
function createInkReplay(svg, strokes, onUpdate, { inkReplayProgress, slideInkReplayTimeline }) {
  let win = svg.ownerDocument.defaultView;
  if (!win || !strokes.length) return;
  let steps = slideInkReplayTimeline(strokes.map(({ style }) => style)), paths = strokes.map((stroke) => {
    let path = overlayPath(svg, stroke.points);
    return path.setAttribute(
      "stroke",
      /^#[\da-f]{3,8}$/iu.test(stroke.style.color) ? stroke.style.color : "#000000"
    ), path.setAttribute("stroke-width", String(Math.min(64, Math.max(0.1, stroke.style.width)))), path.setAttribute("stroke-opacity", String(stroke.style.opacity)), path.setAttribute("pathLength", "1"), path.setAttribute("stroke-dasharray", "1"), path.setAttribute("visibility", "hidden"), { path, sample: inkReplayProgress(stroke.points, stroke.style.pointTimestamps) };
  }), duration = steps.reduce(
    (end, step) => Math.max(end, step.startOffsetMs + step.durationMs),
    0
  ), time = 0, frame, previous = 0, playing = false, active = 0, draw = (index, amount) => {
    let step = steps[index], stroke = step && paths[step.strokeIndex];
    if (!stroke) return;
    let length = stroke.sample?.(amount) ?? amount;
    stroke.path.setAttribute("visibility", length > 0 ? "visible" : "hidden"), stroke.path.setAttribute("stroke-dashoffset", String(1 - length));
  }, paint = () => {
    let previousStep = steps[active - 1];
    for (; previousStep && time < previousStep.startOffsetMs + previousStep.durationMs; )
      draw(active, 0), active--, previousStep = steps[active - 1];
    let step = steps[active];
    for (; step && time >= step.startOffsetMs + step.durationMs; )
      draw(active, 1), active++, step = steps[active];
    step && draw(active, Math.max(0, (time - step.startOffsetMs) / step.durationMs)), onUpdate(time, duration, playing);
  }, advance = (now) => {
    time = Math.min(duration, time + now - previous), previous = now, playing = time < duration, frame = playing ? win.requestAnimationFrame(advance) : void 0, paint();
  }, pause = () => {
    frame !== void 0 && (win.cancelAnimationFrame(frame), frame = void 0), playing = false;
  };
  return paint(), {
    toggle() {
      playing ? pause() : (time === duration && (time = 0), playing = true, previous = win.performance.now(), frame = win.requestAnimationFrame(advance)), paint();
    },
    seek(value) {
      Number.isFinite(value) && (time = Math.max(0, Math.min(duration, value)), paint());
    },
    dispose() {
      pause(), svg.remove();
    }
  };
}

export { createInkReplay };
