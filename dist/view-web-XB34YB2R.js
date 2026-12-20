import { mountViewStyle } from './chunk-XKXWONYI.js';

// raw-css:src/docx/styles/view-web.css?raw
var view_web_default = `.dve-canvas[data-document-view='web'] {
	padding: 0;
}
[data-document-view='web'] > .dve-paper {
	width: calc(100% / var(--dve-zoom, 1)) !important;
	min-height: calc(100% / var(--dve-zoom, 1)) !important;
	padding: 1.5rem clamp(1rem, 4vw, 3rem) !important;
	column-count: auto !important;
	box-shadow: none;
	overflow-wrap: anywhere;
}
[data-document-view='web'] .dve-break-marker,
[data-document-view='web'] .dve-section-end::after,
[data-document-view='web'] > .dve-header-footer-slot {
	display: none !important;
}
`;

// src/docx/view-web.ts
function mountView(host) {
  let style = mountViewStyle(host, view_web_default);
  return { dispose: () => style.remove() };
}

export { mountView };
