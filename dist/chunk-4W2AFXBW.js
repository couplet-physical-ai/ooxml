import { defineDialogFooter } from './chunk-4INH5I6K.js';
import { defineDialog } from './chunk-DHWAV7LQ.js';

// raw-css:src/form/icon-picker.css?raw
var icon_picker_default = `.office-icon-picker .icon-filters {
	display: flex;
	align-items: center;
	gap: 8px;
	margin-bottom: 12px;
}
.office-icon-picker input[type='search'] {
	flex: 1;
	min-width: 0;
	padding: 6px 8px;
	color: var(--office-fg, #252525);
	background: var(--office-surface, #fff);
	border: 1px solid var(--office-border, #888);
	border-radius: 4px;
}
.office-icon-picker .icon-grid {
	display: grid;
	grid-template-columns: repeat(auto-fill, minmax(46px, 1fr));
	gap: 4px;
}
.office-icon-picker .icon-grid button {
	display: grid;
	place-items: center;
	min-height: 44px;
	background: #fff;
	border: 1px solid var(--office-border, #aaa);
	border-radius: 4px;
	cursor: pointer;
}
.office-icon-picker .icon-grid button[aria-pressed='true'] {
	outline: 2px solid var(--office-accent, #2266bb);
	outline-offset: -3px;
}
`;

// src/form/icon-picker.ts
var SVG_NAMESPACE = "http://www.w3.org/2000/svg", ICONS = [
  ["Arrow right", "M4 12h16m-6-6 6 6-6 6"],
  ["Bar chart", "M4 4v16h16M8 16v-4m5 4V7m5 9v-6"],
  ["Bell", "M5 17h14l-2-3V9a5 5 0 0 0-10 0v5zM10 20h4"],
  ["Calendar", "M4 6h16v14H4zM4 10h16M8 4v4m8-4v4"],
  ["Camera", "M3 7h5l2-3h4l2 3h5v13H3zM9 13a3 3 0 1 0 6 0 3 3 0 0 0-6 0z"],
  ["Check mark", "m4 12 5 5L20 6"],
  ["Clock", "M3 12a9 9 0 1 0 18 0 9 9 0 0 0-18 0zm9-5v5l3 2"],
  ["Cloud", "M7 18a4 4 0 1 1 0-8 5 5 0 0 1 9.7 1 3.5 3.5 0 1 1 .8 7z"],
  ["Document", "M6 3h8l4 4v14H6zm8 0v5h4M9 12h6m-6 4h6"],
  ["Envelope", "M3 6h18v12H3zm0 0 9 7 9-7"],
  ["Flag", "M5 21V4c4-3 7 3 14 0v10c-7 3-10-3-14 0"],
  ["Heart", "M12 20 5 13c-6-6 2-12 7-6 5-6 13 0 7 6z"],
  ["Home", "m3 11 9-8 9 8M6 9v12h12V9m-8 12v-6h4v6"],
  ["Light bulb", "M9 17v-3a6 6 0 1 1 6 0v3zm0 3h6"],
  [
    "Location pin",
    "M12 21s-7-6-7-12a7 7 0 0 1 14 0c0 6-7 12-7 12zm0-9a3 3 0 1 0 0-6 3 3 0 0 0 0 6z"
  ],
  ["Lock", "M5 10h14v11H5zm3 0V7a4 4 0 1 1 8 0v3m-4 5v2"],
  ["Person", "M8 7a4 4 0 1 0 8 0 4 4 0 0 0-8 0zM4 21v-2a8 6 0 0 1 16 0v2z"],
  ["Shield", "m12 3 8 3v6c0 4-4 7-8 9-4-2-8-5-8-9V6z"],
  ["Star", "m12 3 3 6 7 1-5 5 1 7-6-3-6 3 1-7-5-5 7-1z"]
];
function pickOfficeIcon(host, labels = {}) {
  let doc = host.ownerDocument, registry = doc.defaultView?.customElements;
  defineDialog(registry), defineDialogFooter(registry);
  let dialog = doc.createElement("office-ui-dialog");
  dialog.heading = labels.heading ?? "Icons", dialog.closeLabel = labels.close ?? null, dialog.style.setProperty("--office-dialog-width", "min(420px, calc(100vw - 32px))");
  let style = doc.createElement("style");
  style.textContent = icon_picker_default;
  let body = doc.createElement("div");
  body.className = "office-icon-picker";
  let filters = doc.createElement("div");
  filters.className = "icon-filters";
  let search = doc.createElement("input");
  search.type = "search", search.placeholder = labels.search ?? "Search icons", search.setAttribute("aria-label", search.placeholder);
  let color = doc.createElement("input");
  color.type = "color", color.value = "#262626", color.setAttribute("aria-label", labels.color ?? "Icon color");
  let grid = doc.createElement("div");
  grid.className = "icon-grid";
  let empty = doc.createElement("p");
  empty.textContent = labels.empty ?? "No matching icons.", empty.setAttribute("role", "status");
  let footer = doc.createElement("office-ui-dialog-footer");
  footer.slot = "footer", filters.append(search, color), body.append(filters, grid, empty), dialog.append(style, body, footer);
  let selected = /* @__PURE__ */ new Set(), nameOf = (name) => labels.iconName?.(name) ?? name, svgOf = (path, stroke, size) => {
    let svg = doc.createElementNS(SVG_NAMESPACE, "svg");
    svg.setAttribute("xmlns", SVG_NAMESPACE), svg.setAttribute("width", String(size)), svg.setAttribute("height", String(size)), svg.setAttribute("viewBox", "0 0 24 24");
    let shape = doc.createElementNS(SVG_NAMESPACE, "path");
    return shape.setAttribute("d", path), shape.setAttribute("stroke", stroke), shape.setAttribute("fill", "none"), shape.setAttribute("stroke-width", "1.75"), shape.setAttribute("stroke-linecap", "round"), shape.setAttribute("stroke-linejoin", "round"), svg.append(shape), svg;
  }, syncSelection = () => {
    footer.state = {
      actions: [
        { id: "cancel", label: labels.cancel ?? "Cancel" },
        {
          id: "insert",
          label: labels.insert ?? "Insert",
          variant: "primary",
          disabled: selected.size === 0
        }
      ]
    };
  }, render = () => {
    let query = search.value.trim().toLocaleLowerCase(), matches = ICONS.filter(
      ([name]) => [name, nameOf(name)].some((label) => label.toLocaleLowerCase().includes(query))
    );
    grid.replaceChildren(
      ...matches.map((icon) => {
        let [name, path] = icon, button = doc.createElement("button");
        return button.type = "button", button.title = nameOf(name), button.setAttribute("aria-label", button.title), button.setAttribute("aria-pressed", String(selected.has(icon))), button.append(svgOf(path, color.value, 26)), button.addEventListener("click", () => {
          selected.delete(icon) || selected.add(icon), button.setAttribute("aria-pressed", String(selected.has(icon))), syncSelection();
        }), button;
      })
    ), empty.hidden = matches.length > 0, syncSelection();
  };
  return search.addEventListener("input", render), color.addEventListener("input", render), render(), new Promise((resolve) => {
    dialog.addEventListener("office-dialog-close", () => {
      queueMicrotask(() => dialog.remove()), resolve([]);
    }), footer.addEventListener("office-dialog-footer-request", (event) => {
      let { id } = event.detail;
      id === "insert" && resolve(
        [...selected].map(([name, path]) => ({
          name: nameOf(name),
          path,
          color: color.value,
          svg: svgOf(path, color.value, 96).outerHTML
        }))
      ), dialog.close();
    }), host.append(dialog), dialog.show();
  });
}

export { pickOfficeIcon };
