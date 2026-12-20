// src/docx/protection-notice.ts
var STYLE = "position:absolute;z-index:40;inset-block-end:48px;inset-inline-start:50%;translate:-50%;max-width:min(32rem,90%);padding:var(--office-space-2) var(--office-space-4);border:var(--office-border-width,1px) solid var(--office-border);border-radius:var(--office-radius-md);background:var(--office-popover,Canvas);color:var(--office-foreground,CanvasText);box-shadow:var(--office-shadow-lg);font:var(--office-font-size-sm,13px)/1.4 var(--office-font,system-ui);pointer-events:none";
var shownNotices = /* @__PURE__ */ new WeakMap();
function showProtectionNotice(view, message) {
  if (view.isDestroyed) return;
  let frame = view.dom.getRootNode().querySelector(".dve-frame") ?? view.dom.parentElement;
  if (!frame) return;
  let notice = frame.querySelector(":scope > .dve-protection-notice"), last = notice && shownNotices.get(notice);
  last && clearTimeout(last.timer);
  let refused = Date.now();
  (!notice || !last || notice.textContent !== message || refused - last.refused > 700) && (notice?.remove(), notice = view.dom.ownerDocument.createElement("div"), notice.className = "dve-protection-notice", notice.setAttribute("role", "alert"), notice.style.cssText = STYLE, frame.append(notice), notice.textContent = message);
  let shown = notice;
  shownNotices.set(shown, { refused, timer: setTimeout(() => shown.remove(), 5e3) });
}

export { showProtectionNotice };
