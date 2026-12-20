// src/ribbon/popup-placement.ts
function placePopup(input) {
  let gap = input.gap ?? 4, margin = input.margin ?? 8, below = Math.max(0, input.viewportHeight - input.anchor.bottom - gap - margin), above = Math.max(0, input.anchor.top - gap - margin), side = input.height > below && above > below ? "above" : "below", room = side === "above" ? above : below, height = Math.min(input.height, room), top = side === "above" ? input.anchor.top - gap - height : input.anchor.bottom + gap;
  return {
    left: Math.max(
      margin,
      Math.min(input.anchor.left, input.viewportWidth - input.width - margin)
    ),
    top: Math.max(margin, top),
    maxHeight: height < input.height ? height : null,
    side
  };
}
function placePopupAt(popup, anchor, options = {}) {
  let view = popup.ownerDocument.defaultView;
  if (!view) return null;
  popup.style.removeProperty("max-height"), popup.dataset.popupCapped !== void 0 && (popup.style.removeProperty("overflow-y"), delete popup.dataset.popupCapped);
  let { width, height } = popup.getBoundingClientRect(), placement = placePopup({
    anchor,
    width,
    height,
    viewportWidth: view.innerWidth,
    viewportHeight: view.innerHeight,
    ...options
  });
  return placement.maxHeight !== null && (popup.style.maxHeight = `${placement.maxHeight}px`, view.getComputedStyle(popup).overflowY === "visible" && (popup.style.overflowY = "auto", popup.dataset.popupCapped = "")), popup.style.left = `${placement.left}px`, popup.style.top = `${placement.top}px`, placement;
}

export { placePopup, placePopupAt };
