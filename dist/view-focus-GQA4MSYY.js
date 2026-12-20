import { mountViewStyle } from './chunk-XKXWONYI.js';
import { translate } from './chunk-Z7YCQDRB.js';
import './chunk-H5AT22L4.js';
import './chunk-XDXV6CB6.js';
import './chunk-IQYJ42MR.js';

// raw-css:src/docx/styles/view-focus.css?raw
var view_focus_default = `.dve-frame[data-focus-view] {
	position: fixed;
	inset: 0;
	z-index: 2147483647;
}
.dve-frame[data-focus-view]
	> :is(.dve-ribbon, .dve-titlebar, [data-quick-access-row], .dve-status, .dve-search-panel) {
	display: none !important;
}
.dve-frame[data-focus-view] > .dve-body > :not(.dve-canvas) {
	display: none !important;
}
.dve-focus-exit {
	align-self: center;
	margin: 0.4rem;
	padding: 0.25rem 0.8rem;
	font: inherit;
	color: var(--ink);
	background: var(--surface);
	border: 1px solid var(--line);
	border-radius: 4px;
}
`;

// src/docx/view-focus.ts
function mountView(host) {
  let { frame, element } = host, style = mountViewStyle(host, view_focus_default), exit = document.createElement("button");
  exit.type = "button", exit.className = "dve-focus-exit", exit.addEventListener("click", host.leave);
  let label = () => exit.textContent = translate(host.locale(), "Exit Focus");
  label(), frame.append(exit);
  let root = element.shadowRoot, fullscreen = () => root?.fullscreenElement === frame, entered = false, disposed = false;
  function changed() {
    fullscreen() ? entered = true : entered && host.leave();
  }
  return frame.addEventListener("fullscreenchange", changed), frame.requestFullscreen?.().then(() => {
    disposed && fullscreen() && frame.ownerDocument.exitFullscreen?.().catch(() => {
    });
  }).catch(() => {
  }), {
    sync: label,
    dispose() {
      disposed = true, frame.removeEventListener("fullscreenchange", changed), fullscreen() && frame.ownerDocument.exitFullscreen?.().catch(() => {
      }), exit.remove(), style.remove();
    }
  };
}

export { mountView };
