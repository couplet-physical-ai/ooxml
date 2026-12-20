import { placePopup } from './chunk-7X42NJZ3.js';

// src/ribbon/top-layer.ts
function showInTopLayer(pop) {
  typeof pop.showPopover == "function" && (pop.popover = "manual", pop.showPopover());
}
function hideFromTopLayer(pop) {
  pop.matches?.(":popover-open") && pop.hidePopover();
}
function centreInList(list, item) {
  list.scrollTop = Math.max(0, item.offsetTop - (list.clientHeight - item.offsetHeight) / 2);
}
var EDGE = 8, GAP = 2;
function placePopover(pop, box, align = "start") {
  let view = pop.ownerDocument.defaultView;
  pop.style.maxHeight = "";
  let width = pop.offsetWidth, height = pop.offsetHeight, placement = placePopup({
    anchor: {
      left: align === "end" ? box.right - width : box.left,
      top: box.top,
      bottom: box.bottom
    },
    width,
    height,
    viewportWidth: view?.innerWidth ?? 1024,
    viewportHeight: view?.innerHeight ?? 768,
    gap: GAP,
    margin: EDGE
  });
  if (placement.maxHeight !== null) {
    let room = placement.maxHeight;
    pop.style.maxHeight = `${room}px`;
    let excess = pop.offsetHeight - room;
    excess > 0 && (pop.style.maxHeight = `${Math.max(0, room - excess)}px`), view?.getComputedStyle(pop).overflowY === "visible" && (pop.style.overflowY = "auto");
  }
  pop.style.top = `${placement.top}px`, pop.style.left = `${placement.left}px`;
}

export { centreInList, hideFromTopLayer, placePopover, showInTopLayer };
