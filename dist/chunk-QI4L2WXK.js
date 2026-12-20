// src/pointer-gesture.ts
function ownsCaptureLoss(owner, event) {
  return event.target === owner;
}
function trackPointerPan(owner, start, onMove, onEnd) {
  let left = owner.scrollLeft, top = owner.scrollTop;
  return trackPointerGesture(owner, start.pointerId, {
    move: (event) => {
      Math.hypot(start.clientX - event.clientX, start.clientY - event.clientY) < 4 || (owner.scrollLeft = left + start.clientX - event.clientX, owner.scrollTop = top + start.clientY - event.clientY, onMove());
    },
    commit: onEnd,
    cancel: onEnd
  });
}
function trackPointerGesture(owner, pointerId, callbacks) {
  let win = owner.ownerDocument.defaultView, Abort = win?.AbortController ?? AbortController, events = new Abort(), options = { signal: events.signal }, active = true, finish = (event) => {
    active && (active = false, events.abort(), owner.hasPointerCapture?.(pointerId) && owner.releasePointerCapture(pointerId), event ? callbacks.commit(event) : callbacks.cancel());
  };
  return owner.addEventListener(
    "pointermove",
    (event) => {
      event.pointerId === pointerId && callbacks.move(event);
    },
    options
  ), owner.addEventListener(
    "pointerup",
    (event) => {
      event.pointerId === pointerId && finish(event);
    },
    options
  ), owner.addEventListener(
    "pointercancel",
    (event) => {
      event.pointerId === pointerId && finish();
    },
    options
  ), owner.addEventListener(
    "lostpointercapture",
    (event) => {
      event.pointerId === pointerId && ownsCaptureLoss(owner, event) && finish();
    },
    options
  ), owner.ownerDocument.addEventListener(
    "keydown",
    (event) => {
      event.key === "Escape" && (event.preventDefault(), finish());
    },
    options
  ), win?.addEventListener("blur", () => finish(), options), owner.setPointerCapture?.(pointerId), () => finish();
}

export { ownsCaptureLoss, trackPointerGesture, trackPointerPan };
