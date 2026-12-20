import { getIcon } from './chunk-BLDJNF5J.js';
import { svg, html } from 'lit';

function glyph(name, className = "glyph", hidden = false) {
  let found = getIcon(name);
  return html`<svg
		class=${className}
		viewBox=${found?.viewBox ?? "0 0 20 20"}
		aria-hidden="true"
		?data-painted=${!!found}
		?hidden=${hidden}
	>${found ? svg`<path d=${found.d}></path>` : ""}</svg>`;
}

export { glyph };
