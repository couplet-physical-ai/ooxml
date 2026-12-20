import { pictureStyleTileSvg } from './chunk-XHJJUU4V.js';
import { buildMailings } from './chunk-JSYSA4ZH.js';
import { drawingPositions } from './chunk-3LT6TJYK.js';
import { normalizeReviewDisplay } from './chunk-ZZUX2FBI.js';
import { reapplyRibbonVisibility } from './chunk-WOFLDOT6.js';
import { buildReferences } from './chunk-SQRRQOZ2.js';
import { VML_EDIT_REASON, selectedPicturePos, VML_CROP_REASON, pictureWrapOf } from './chunk-2AZB2GWX.js';
import { buildEquationPanel, equationSplit } from './chunk-ANRZNAGD.js';
import { selectedShape, shapeWrapOf } from './chunk-CBKCDKX5.js';
import { textDirectionCellAvailable } from './chunk-IGOO5A6Z.js';
import { setComboValue, comboBox, FONT_FAMILIES, parseFontFamily, FONT_SIZES, parseFontSize } from './chunk-LACM3QU7.js';
import { shapeSpecOf, parsePlacement, isDrawingWrap } from './chunk-SSC5GBMW.js';
import { DOCUMENT_VIEWS, isDocumentView } from './chunk-XKXWONYI.js';
import { selectedDiagramNode, loadedSmartArtKit, parseDiagram, loadSmartArtKit } from './chunk-RGEZWTHL.js';
import { schema } from './chunk-QGWYIPRI.js';
import { attachRibbonOverflow, refitRibbon } from './chunk-6IHET2RT.js';
import { preloadDesignGallery, designControl } from './chunk-QXQX7BJN.js';
import { panelOf, isTabHidden, setTabHidden, selectTab, panelsOf, fileButton, tabButtons } from './chunk-PRM37JPW.js';
import { group, menuSelect, stack, tool, row, colorSplit, splitInline, launcher, spinner } from './chunk-MYBHPSZO.js';
import { openColorGridPopover } from './chunk-BIMWSURU.js';
import { closeRibbonPopover, mountPopover } from './chunk-YT74G3VA.js';
import { emit } from './chunk-KGFONXPF.js';
import { translate, findLocalizedControl, normalizeEditorLocale, localizeElement, localeOf, loadTableLocalization } from './chunk-Z7YCQDRB.js';
import { lineWeights, aspectRatioLabels, transparencies } from './chunk-XDXV6CB6.js';
import { canCaptureDisplay } from './chunk-4KOXU7WR.js';
import { defineRibbon, runKeyTips, assignKeyTips } from './chunk-H3QEETLK.js';
import { defineGallery } from './chunk-CKDVQ2AH.js';
import { drawingWrapOf, describeParagraphFormatChange, formatChangeText, NUMBERING_CHANGE_TEXT, describeRunFormatChange, CELL_REVISION_TEXT, isCellRevisionKind, isValidLanguageTag, PAGE_SIZES, lineSpacingOptions, PAGE_SIZE_OPTIONS } from 'ooxml-core/docx';
import { PICTURE_STYLES } from 'ooxml-core/drawingml';
import { closeHistory } from 'prosemirror-history';
import { paragraphFormattingRevision, paragraphFromAttrs, inlineNodeRun, tablePropertyRevisionOf, cellMarkOf, collectRevisionRanges, selectedChart } from 'ooxml-core/docx/ui';
import { DIAGRAM_ADD_SHAPE_COMMANDS, DIAGRAM_DESIGN_GROUPS, DIAGRAM_ADD_SHAPE_LABEL, DIAGRAM_DESIGN_COMMANDS } from 'ooxml-core/diagram/ui';

var NS = "http://www.w3.org/2000/svg", inches = (twips) => `${+(twips / 1440).toFixed(2)}"`;
function shape(name, attrs) {
  let el = document.createElementNS(NS, name);
  for (let [key, value] of Object.entries(attrs)) el.setAttribute(key, String(value));
  return el;
}
function page(w, h, ...body) {
  let svg = document.createElementNS(NS, "svg");
  return svg.setAttribute("viewBox", `0 0 ${w + 2} ${h + 2}`), svg.setAttribute("width", String((w + 2) * 1.4)), svg.setAttribute("height", String((h + 2) * 1.4)), svg.setAttribute("aria-hidden", "true"), svg.classList.add("gallery-thumb"), svg.append(shape("rect", { x: 1, y: 1, width: w, height: h, class: "thumb-page" }), ...body), svg;
}
var lines = (x, y, w, h, count = 5) => Array.from(
  { length: count },
  (_, i) => shape("line", {
    x1: x,
    x2: x + Math.max(w, 1),
    y1: y + h * (i + 0.5) / count,
    y2: y + h * (i + 0.5) / count,
    class: "thumb-line"
  })
), MARGIN_INCHES = {
  normal: [1, 1],
  narrow: [0.5, 0.5],
  moderate: [1, 0.75],
  wide: [1, 2]
};
function borderThumb(value) {
  let svg = document.createElementNS(NS, "svg");
  svg.setAttribute("viewBox", "0 0 20 20"), svg.setAttribute("width", "22"), svg.setAttribute("height", "22"), svg.setAttribute("aria-hidden", "true"), svg.classList.add("gallery-thumb");
  let on = {
    bottom: ["b"],
    top: ["t"],
    left: ["l"],
    right: ["r"],
    all: ["t", "b", "l", "r", "h", "v"],
    outside: ["t", "b", "l", "r"],
    insideH: ["h"],
    insideV: ["v"],
    horizontal: ["h"],
    none: []
  }, edges = {
    t: [3, 3, 17, 3],
    b: [3, 17, 17, 17],
    l: [3, 3, 3, 17],
    r: [17, 3, 17, 17],
    h: [3, 10, 17, 10],
    v: [10, 3, 10, 17]
  }, active = new Set(on[value] ?? []);
  for (let [edge, [x1, y1, x2, y2]] of Object.entries(edges))
    svg.append(
      shape("line", {
        x1,
        y1,
        x2,
        y2,
        class: active.has(edge) ? "thumb-edge-on" : "thumb-edge-off"
      })
    );
  return svg;
}
function spacingThumb(value) {
  let twips = Number(/^auto:(\d+)$/.exec(value)?.[1] ?? 240), gap = Math.max(3, Math.min(9, twips / 240 * 3.5)), svg = document.createElementNS(NS, "svg");
  svg.setAttribute("viewBox", "0 0 24 24"), svg.setAttribute("width", "24"), svg.setAttribute("height", "24"), svg.setAttribute("aria-hidden", "true"), svg.classList.add("gallery-thumb");
  let top = 12 - gap;
  for (let y of [top, 12, 12 + gap])
    svg.append(shape("line", { x1: 8, x2: 21, y1: y, y2: y, class: "thumb-line thumb-line-dark" }));
  return svg.append(shape("path", { d: "M4 4v16M2 6l2-2 2 2M2 18l2 2 2-2", class: "thumb-arrow" })), svg;
}
function galleryLook(kind, value, say = (text) => text) {
  if (kind === "pictureStyle") {
    let spec = PICTURE_STYLES.find((item) => item.key === value);
    if (spec) {
      let svg = new DOMParser().parseFromString(pictureStyleTileSvg(spec), "image/svg+xml"), thumb = document.importNode(svg.querySelector("svg"), true);
      return thumb.classList.add("gallery-thumb"), thumb.setAttribute("aria-hidden", "true"), { thumb };
    }
  }
  if (kind === "drawingPosition") {
    let [v, h] = value.split("-"), x = h === "left" ? 5 : h === "right" ? 21 : 13, y = v === "top" ? 5 : v === "bottom" ? 28 : 16;
    return {
      thumb: page(
        32,
        40,
        ...lines(5, 5, 24, 32, 9),
        shape("rect", { x, y, width: 8, height: 8, class: "thumb-page thumb-edge-on" })
      ),
      detail: say(value === "inline" ? "In Line with Text" : "With Text Wrapping")
    };
  }
  if (kind === "margins") {
    let [top2, side] = MARGIN_INCHES[value] ?? [1, 1], k = 4;
    return {
      thumb: page(30, 40, ...lines(1 + side * k, 1 + top2 * k, 30 - side * 2 * k, 40 - top2 * 2 * k)),
      detail: `${say("Top")}: ${top2}"  ${say("Bottom")}: ${top2}"  ${say("Left")}: ${side}"  ${say("Right")}: ${side}"`
    };
  }
  if (kind === "size") {
    let [w, h] = PAGE_SIZES[value] ?? [12240, 15840], scale = 44 / 24480, width = Math.round(w * scale), height = Math.round(h * scale);
    return {
      thumb: page(width, height, ...lines(4, 5, width - 6, height - 9, 4)),
      detail: `${inches(w)} x ${inches(h)}`
    };
  }
  if (kind === "orientation")
    return {
      thumb: value === "landscape" ? page(44, 32, ...lines(5, 5, 34, 22, 4)) : page(32, 44, ...lines(5, 5, 22, 34, 6))
    };
  if (kind === "columns") {
    if (value === "left" || value === "right") {
      let first = value === "left" ? 6 : 13;
      return {
        thumb: page(
          30,
          40,
          ...lines(4, 5, first, 30, 6),
          ...lines(4 + first + 3, 5, 19 - first, 30, 6)
        )
      };
    }
    let count = Number(value) || 1, gap = 3, width = (22 - gap * (count - 1)) / count, columns = Array.from(
      { length: count },
      (_, i) => lines(4 + i * (width + gap), 5, width, 30, 6)
    );
    return { thumb: page(30, 40, ...columns.flat()) };
  }
  if (kind === "pageNumber") {
    let [position, align, format] = value.split(":"), number = shape("text", {
      x: align === "left" ? 5 : align === "right" ? 27 : 16,
      y: position === "top" ? 6 : 39,
      "font-size": 3,
      "text-anchor": align === "left" ? "start" : align === "right" ? "end" : "middle",
      fill: "currentColor"
    });
    return number.textContent = format === "pageOfTotal" ? "1 / 2" : "1", { thumb: page(30, 40, ...lines(5, 10, 22, 22, 6), number) };
  }
  if (kind === "borders") return { thumb: borderThumb(value) };
  if (kind === "lineSpacing") return { thumb: spacingThumb(value) };
  let top = { top: 5, center: 15, bottom: 25, both: 5 }[value] ?? 5, both = value === "both";
  return { thumb: page(30, 40, ...lines(5, top, 20, both ? 30 : 10, both ? 7 : 3)) };
}

// src/docx/ribbon-gallery-menu.ts
function menuGallery(label2, icon, kind, values, action2, options = {}) {
  let wrap = menuSelect(label2, icon, values, action2, options);
  wrap.classList.add("ribbon-menu-gallery");
  let control = wrap.querySelector("select");
  control.setAttribute("aria-haspopup", "menu");
  let open = () => {
    control.disabled || openGallery(wrap, control, kind, options.commands ?? []);
  };
  return wrap.addEventListener("click", (event) => {
    control.disabled || (event.preventDefault(), open());
  }), control.addEventListener("keydown", (event) => {
    (event.key === "Enter" || event.key === " " || event.key === "ArrowDown") && (event.preventDefault(), open());
  }), wrap;
}
function openGallery(anchor, control, kind, commands) {
  let pop = document.createElement("div");
  pop.className = "ribbon-popover ribbon-gallery-menu", kind === "pictureStyle" && pop.classList.add("picture-style-gallery"), pop.setAttribute("role", "menu"), pop.setAttribute("aria-label", control.getAttribute("aria-label") ?? "");
  let locale = localeOf(anchor), say = (text) => translate(locale, text);
  for (let option of [...control.options]) {
    let look = galleryLook(kind, option.value, say), item = document.createElement("button");
    item.type = "button", item.setAttribute("role", "menuitemradio"), item.setAttribute("aria-checked", String(option.value === control.value)), item.dataset.value = option.value, item.disabled = option.disabled;
    let reason = option.getAttribute("aria-description");
    item.disabled && reason && (item.title = reason, item.setAttribute("aria-description", reason));
    let name = document.createElement("span");
    name.className = "gallery-name", name.textContent = option.textContent;
    let words = document.createElement("span");
    if (words.className = "gallery-words", words.append(name), look.detail) {
      let detail = document.createElement("span");
      detail.className = "gallery-detail", detail.textContent = look.detail, words.append(detail);
    }
    item.append(look.thumb), kind === "pictureStyle" ? (item.title = option.textContent ?? "", item.setAttribute("aria-label", item.title)) : item.append(words), item.addEventListener("mousedown", (event) => event.preventDefault()), item.addEventListener("click", () => {
      closeRibbonPopover(), control.focus({ preventScroll: true }), control.value = option.value, control.dispatchEvent(new Event("change", { bubbles: true }));
    }), pop.append(item);
  }
  for (let command of commands) {
    let item = document.createElement("button");
    item.type = "button", item.setAttribute("role", "menuitem"), item.className = "gallery-command", item.textContent = say(command.label), item.addEventListener("mousedown", (event) => event.preventDefault()), item.addEventListener("click", () => {
      closeRibbonPopover(), control.focus({ preventScroll: true }), emit(anchor, "ribbon-action", command.action);
    }), pop.append(item);
  }
  if (!mountPopover(anchor, pop, control)) return;
  let items = [...pop.querySelectorAll("button:not(:disabled)")], focus = (index) => {
    items.forEach((item, i) => item.tabIndex = i === index ? 0 : -1), items[index]?.focus();
  };
  focus(
    Math.max(
      0,
      items.findIndex((item) => item.getAttribute("aria-checked") === "true")
    )
  ), pop.addEventListener("keydown", (event) => {
    if (event.key === "Tab") {
      closeRibbonPopover(), control.focus({ preventScroll: true });
      return;
    }
    let current = items.findIndex((item) => item === event.target), last = items.length - 1, step = kind === "pictureStyle" ? items.filter((item) => item.offsetTop === items[0]?.offsetTop).length : 1, next = event.key === "Home" ? 0 : event.key === "End" ? last : kind === "pictureStyle" && event.key === "ArrowRight" ? (current + 1) % items.length : kind === "pictureStyle" && event.key === "ArrowLeft" ? (current + last) % items.length : event.key === "ArrowDown" ? (current + step) % items.length : event.key === "ArrowUp" ? (current + items.length - step) % items.length : void 0;
    next !== void 0 && (event.preventDefault(), focus(next));
  });
}

// src/docx/arrange-ribbon.ts
var WRAPS = [
  ["inline", "In Line with Text"],
  ["square", "Square"],
  ["tight", "Tight"],
  ["through", "Through"],
  ["topAndBottom", "Top and Bottom"],
  ["behind", "Behind Text"],
  ["front", "In Front of Text"]
], positions = [
  ["inline", "In Line with Text"],
  ["top-left", "Top Left"],
  ["top-center", "Top Center"],
  ["top-right", "Top Right"],
  ["center-left", "Middle Left"],
  ["center-center", "Middle Center"],
  ["center-right", "Middle Right"],
  ["bottom-left", "Bottom Left"],
  ["bottom-center", "Bottom Center"],
  ["bottom-right", "Bottom Right"]
];
function menu(key, label2, icon, values, action2 = (value) => ({ type: "arrange", key, value }), inline = key !== "wrap" && key !== "direction") {
  let wrapper = menuSelect(label2, icon, values, action2, {
    momentary: true,
    inline
  });
  return wrapper.querySelector("select").dataset.arrange = key, wrapper;
}
function textDirectionMenu(inline = false) {
  return menu(
    "direction",
    "Text Direction",
    "textBox",
    [
      ["horizontal", "Horizontal"],
      ["clockwise", "Rotate Text 90\xB0"],
      ["counterclockwise", "Rotate Text 270\xB0"]
    ],
    void 0,
    inline
  );
}
function arrangeButton(label2, icon, key) {
  let control = tool(label2, icon, { type: "arrange", key, value: "" }, { inline: true });
  return control.dataset.arrange = key, control;
}
function buildArrangeGroup(kind) {
  let position = menuGallery(
    "Position",
    "pageNumber",
    "drawingPosition",
    positions,
    (value) => ({ type: "arrange", key: "position", value }),
    { momentary: true }
  );
  return position.classList.add("ribbon-position"), position.querySelector("select").dataset.arrange = "position", group(
    "Arrange",
    position,
    menu(
      "wrap",
      "Wrap text",
      "columns",
      [
        ...WRAPS,
        ["move", "Move with Text"],
        ["fix", "Fix Position on Page"],
        ["default", "Set as Default Layout"],
        ["points", "Edit Wrap Points (unavailable)"]
      ],
      (value) => kind && isDrawingWrap(value) ? { type: kind, key: "wrap", value } : { type: "arrange", key: "wrap", value }
    ),
    stack(
      menu("order", "Bring Forward", "bringForward", [
        ["forward", "Bring Forward"],
        ["first", "Bring to Front"],
        ["front", "In Front of Text"]
      ]),
      menu("order", "Send Backward", "sendBackward", [
        ["backward", "Send Backward"],
        ["last", "Send to Back"],
        ["behind", "Behind Text"]
      ]),
      arrangeButton("Selection Pane", "selectionPane", "pane")
    ),
    stack(
      menu("align", "Align", "columns", [
        ["page", "Align to Page"],
        ["margin", "Align to Margin"],
        ["selected", "Align Selected Objects"],
        ["left", "Align Left"],
        ["center", "Align Center"],
        ["right", "Align Right"],
        ["top", "Align Top"],
        ["middle", "Align Middle"],
        ["bottom", "Align Bottom"],
        ["x", "Distribute Horizontally"],
        ["y", "Distribute Vertically"]
      ]),
      menu("group", "Group", "shapes", [
        ["group", "Group"],
        ["ungroup", "Ungroup"]
      ]),
      menu("rotate", "Rotate", "orientation", [
        ["right", "Rotate Right 90\xB0"],
        ["left", "Rotate Left 90\xB0"],
        ["flipH", "Flip Horizontal"],
        ["flipV", "Flip Vertical"],
        ["more", "More Rotation Options"]
      ])
    ),
    stack(arrangeButton("Alt Text", "textBox", "alt"))
  );
}
function syncArrange(toolbar, state, editable, locale, printLayout) {
  let positions2 = drawingPositions(state), node = positions2.length ? state.doc.nodeAt(state.selection.from) : null, drawing = editable && !!node, floated = drawing && !!node?.attrs.anchored, vml = node?.attrs.vmlFloat === true, lockedVml = vml && !node?.attrs.vmlPicture, spec = node ? shapeSpecOf(node) : void 0, reason = editable ? "Select a drawing first." : "Editing is unavailable.", parent = node && state.doc.resolve(state.selection.from).parent, groupable = positions2.length >= 2 && positions2.length <= 100 && positions2.every((pos) => {
    let item = state.doc.nodeAt(pos), shape2 = item && shapeSpecOf(item);
    return item?.attrs.anchored && shape2?.editable && !shape2.groupChildren && !shape2.text?.length && !item.attrs.textBoxContent && !item.attrs.altText && !item.attrs.title && !item.marks.length && state.doc.resolve(pos).parent === parent;
  }), ungroupable = positions2.length === 1 && !!(spec?.groupCanUngroup && !(spec.rotation || spec.flipH || spec.flipV) && !node?.attrs.altText && !node?.attrs.title), alignable = positions2.length > 0 && positions2.every((pos) => !!state.doc.nodeAt(pos)?.attrs.anchored);
  for (let control of toolbar.querySelectorAll("select[data-arrange]")) {
    let key = control.dataset.arrange, unavailable;
    editable ? key === "direction" ? !node?.attrs.textBoxContent && !textDirectionCellAvailable(state) && (unavailable = "Select a text box or editable table cell.") : (key === "align" || key === "group") && !printLayout ? unavailable = "Switch to Print Layout to arrange drawings." : drawing ? key === "rotate" && lockedVml ? unavailable = VML_EDIT_REASON : key === "align" && !alignable ? unavailable = "Select a floating drawing." : key === "group" && !(floated && (groupable || ungroupable)) && (unavailable = "Select two or more floating shapes in one paragraph.") : unavailable = reason : unavailable = "Editing is unavailable.";
    let possible = unavailable === void 0;
    control.disabled = !possible;
    let description = unavailable && translate(locale, unavailable);
    control.title = description ?? control.getAttribute("aria-label") ?? "", description ? control.setAttribute("aria-description", description) : control.removeAttribute("aria-description");
    let disableOption = (value, disabled, reason2) => {
      let option = [...control.options].find((candidate) => candidate.value === value);
      option && (option.disabled = disabled, option.title = disabled && reason2 ? translate(locale, reason2) : "", option.title ? option.setAttribute("aria-description", option.title) : option.removeAttribute("aria-description"));
    };
    if (key === "wrap") {
      control.value = node ? drawingWrapOf(!!node.attrs.anchored, parsePlacement(node.attrs.placement)) : "";
      let reason2 = printLayout ? "Select a floating drawing." : "Switch to Print Layout to arrange drawings.";
      disableOption("move", !floated || !printLayout, reason2), disableOption("fix", !floated || !printLayout, reason2), disableOption("points", true, "Wrap point editing is unavailable.");
    }
    if ((key === "wrap" || key === "position") && disableOption("inline", vml, VML_EDIT_REASON), key === "order")
      for (let value of ["forward", "first", "backward", "last"]) disableOption(value, !floated);
    if (key === "align")
      for (let [value, count] of [
        ["selected", 2],
        ["x", 3],
        ["y", 3]
      ])
        disableOption(
          value,
          positions2.length < count,
          value === "selected" ? "Select two or more floating drawings." : void 0
        );
    key === "group" && (disableOption("group", !groupable, "Select two or more floating shapes in one paragraph."), disableOption("ungroup", !ungroupable));
  }
  for (let button of toolbar.querySelectorAll('button[data-arrange="alt"]'))
    button.disabled = !drawing || lockedVml, button.title = lockedVml ? translate(locale, VML_EDIT_REASON) : drawing ? button.getAttribute("aria-label") ?? "" : translate(locale, reason), lockedVml ? button.setAttribute("aria-description", button.title) : button.removeAttribute("aria-description");
  for (let button of toolbar.querySelectorAll('button[data-arrange="pane"]'))
    button.disabled = false;
}

// src/docx/table-ribbon-keys.ts
var TABLE_TABS = ["table-design", "table-layout"], TABLE_LOOK_OPTIONS = [
  ["firstRow", "Header Row", false],
  ["lastRow", "Total Row", false],
  ["firstColumn", "First Column", false],
  ["lastColumn", "Last Column", false],
  ["noHBand", "Banded Rows", true],
  ["noVBand", "Banded Columns", true]
];

// src/docx/keyboard.ts
var parsed = /* @__PURE__ */ new Map();
function parse(spec) {
  let result = parsed.get(spec);
  if (result) return result;
  let parts = spec.split("+"), key = (parts.pop() ?? "").toLowerCase(), modifiers = new Set(parts.map((part) => part.toLowerCase()));
  return result = {
    mod: modifiers.has("mod"),
    shift: modifiers.has("shift"),
    alt: modifiers.has("alt"),
    key,
    tap: key === "alt" && !modifiers.size
  }, parsed.set(spec, result), result;
}
function isMacPlatform() {
  if (typeof navigator > "u") return false;
  let platform = navigator.userAgentData?.platform ?? navigator.platform ?? "";
  return /mac|iphone|ipad|ipod/i.test(platform);
}
function matchesKeys(event, spec, mac) {
  let wanted = parse(spec);
  if (wanted.tap) return false;
  let mod = mac ? event.metaKey : event.ctrlKey, foreign = mac ? event.ctrlKey : event.metaKey;
  return mod === wanted.mod && !foreign && event.shiftKey === wanted.shift && event.altKey === wanted.alt && event.key.toLowerCase() === wanted.key;
}
var DISPLAY = { escape: "Esc", contextmenu: "Menu", " ": "Space" };
function formatKeys(spec, mac) {
  return spec.split("+").map((part) => {
    let lower = part.toLowerCase();
    return lower === "mod" ? mac ? "\u2318" : "Ctrl" : lower === "shift" ? mac ? "\u21E7" : "Shift" : lower === "alt" ? mac ? "\u2325" : "Alt" : DISPLAY[lower] ?? (part.length === 1 ? part.toUpperCase() : part);
  }).join(mac ? "" : "+");
}
function createShortcutRegistry(actions) {
  let shortcuts = [
    { id: "find", keys: ["Mod+F"], label: "shortcut.find", editing: false, run: actions.find },
    {
      id: "replace",
      keys: ["Mod+H"],
      label: "shortcut.replace",
      editing: true,
      run: actions.replace
    },
    {
      id: "add-comment",
      keys: ["Mod+Alt+M"],
      label: "shortcut.addComment",
      editing: true,
      nonAppleOnly: true,
      run: actions.addComment
    },
    { id: "save", keys: ["Mod+S"], label: "shortcut.save", editing: false, run: actions.save },
    { id: "print", keys: ["Mod+P"], label: "shortcut.print", editing: false, run: actions.print },
    {
      id: "next-region",
      keys: ["F6"],
      label: "shortcut.nextRegion",
      editing: false,
      run: () => actions.moveRegion(1)
    },
    {
      id: "previous-region",
      keys: ["Shift+F6"],
      label: "shortcut.previousRegion",
      editing: false,
      run: () => actions.moveRegion(-1)
    },
    {
      id: "focus-ribbon",
      keys: ["F10", "Alt"],
      label: "shortcut.focusRibbon",
      editing: false,
      run: actions.focusRibbon
    },
    {
      id: "context-menu",
      keys: ["Shift+F10", "ContextMenu"],
      label: "shortcut.contextMenu",
      editing: false,
      run: actions.contextMenu
    },
    {
      id: "escape",
      keys: ["Escape"],
      label: "shortcut.escape",
      editing: false,
      run: actions.escape
    },
    {
      id: "help",
      keys: ["Mod+/", "F1"],
      label: "shortcut.help",
      editing: false,
      run: actions.help
    }
  ], attempt = (shortcut, context) => shortcut.editing && context.readOnly || context.disabled?.has(shortcut.id) ? "blocked" : shortcut.run() === false ? "ignored" : "ran", shown2 = (shortcut, mac) => shortcut.keys.filter((spec) => !(mac && (shortcut.nonAppleOnly || parse(spec).tap)));
  return {
    shortcuts,
    dispatch(event, context) {
      for (let shortcut of shortcuts)
        if (!(context.mac && shortcut.nonAppleOnly) && shortcut.keys.some((spec) => matchesKeys(event, spec, context.mac)))
          return attempt(shortcut, context);
      return "ignored";
    },
    dispatchAltTap(context) {
      if (context.mac) return "ignored";
      let shortcut = shortcuts.find((item) => item.keys.some((spec) => parse(spec).tap));
      return shortcut ? attempt(shortcut, context) : "ignored";
    },
    keysFor(id, mac) {
      let shortcut = shortcuts.find((item) => item.id === id);
      return shortcut ? shown2(shortcut, mac).map((spec) => formatKeys(spec, mac)) : [];
    }
  };
}
function installKeyboard(host, registry, context) {
  let altPending = false, onKeyDown = (event) => {
    if (altPending = event.key === "Alt" && !event.ctrlKey && !event.metaKey && !event.shiftKey, event.defaultPrevented || event.isComposing || event.getModifierState("AltGraph")) return;
    registry.dispatch(event, context()) !== "ignored" && event.preventDefault();
  }, onKeyUp = (event) => {
    let tapped = altPending && event.key === "Alt";
    altPending = false, tapped && registry.dispatchAltTap(context()) !== "ignored" && event.preventDefault();
  };
  return host.addEventListener("keydown", onKeyDown), host.addEventListener("keyup", onKeyUp), () => {
    host.removeEventListener("keydown", onKeyDown), host.removeEventListener("keyup", onKeyUp);
  };
}

// src/docx/binding-labels.ts
var INSERT_LINK_BINDING = "Mod-k", INSERT_COLUMN_BREAK_BINDING = "Mod-Shift-Enter";
function insertLinkShortcutKeys(mac) {
  return formatKeys(INSERT_LINK_BINDING.replaceAll("-", "+"), mac);
}
var FIELD_BINDING_LABELS = {
  F9: "menu.updateField",
  "Shift-F9": "menu.toggleFieldCodes",
  "Alt-F9": "shortcut.toggleAllFieldCodes",
  "Mod-F11": "shortcut.lockFields",
  "Mod-Shift-F11": "shortcut.unlockFields",
  "Mod-Shift-F9": "shortcut.unlinkFields"
}, EDITOR_BINDING_LABELS = {
  "Mod-z": "Undo",
  "Mod-y": "Redo",
  "Mod-Shift-z": "Redo",
  "Mod-b": "Bold",
  "Mod-i": "Italic",
  "Mod-u": "Underline",
  "Mod-Shift-k": "Small caps",
  "Mod-l": "Align left",
  "Mod-e": "Align center",
  "Mod-r": "Align right",
  "Mod-j": "Justify",
  "Mod-Shift-.": "Grow font",
  "Mod-Shift-,": "Shrink font",
  "Mod-=": "Subscript",
  "Mod-Shift-=": "Superscript",
  "Mod-Space": "Clear formatting",
  "Shift-Enter": "shortcut.lineBreak",
  Tab: "Increase list level",
  "Shift-Tab": "Decrease list level",
  "Mod-Enter": "Insert page break",
  [INSERT_COLUMN_BREAK_BINDING]: "Insert column break"
}, EXTERNAL_HINTS = {
  "Find and replace": "Mod+F",
  Replace: "Mod+H",
  Print: "Mod+P",
  "Select all": "Mod+A",
  Copy: "Mod+C",
  Cut: "Mod+X",
  Paste: "Mod+V"
};
function shortcutHint(label2, mac = isMacPlatform()) {
  if (label2 === "Insert link") return insertLinkShortcutKeys(mac);
  let external = EXTERNAL_HINTS[label2];
  if (external) return formatKeys(external, mac);
  let binding = Object.entries(EDITOR_BINDING_LABELS).find(([, name]) => name === label2)?.[0];
  return binding ? formatKeys(binding.replaceAll("-", "+"), mac) : void 0;
}

// src/docx/ribbon-home-menus.ts
function split(main, label2, choices, action2, large = false) {
  let control = splitInline(main, label2, choices, action2);
  return control.classList.add("ribbon-command-split"), large && control.classList.add("ribbon-command-split-large"), control;
}
function pasteSplit() {
  return split(
    tool("Paste", "paste", { type: "clipboard", key: "paste" }, { large: true }),
    "Paste options",
    [
      ["paste", "Paste"],
      ["text", "Keep text only"],
      ["special", "Paste Special..."]
    ],
    (value) => value === "special" ? { type: "formatDialog", kind: "pasteSpecial" } : { type: "clipboard", key: "paste", plainText: value === "text" },
    true
  );
}
function underlineSplit() {
  let control = split(
    tool("Underline", "underline", { type: "format", key: "underline" }),
    "Underline style",
    [
      ["single", "Single"],
      ["double", "Double"],
      ["dotted", "Dotted"],
      ["dash", "Dashed"],
      ["wave", "Wave"],
      ["none", "(none)"],
      ["color", "Underline color"]
    ],
    (value) => ({ type: "underline", value })
  ), menu3 = control.querySelector("select");
  return control.addEventListener(
    "change",
    (event) => {
      menu3.value === "color" && (event.stopPropagation(), menu3.selectedIndex = -1, openColorGridPopover(
        menu3.parentElement ?? menu3,
        (value, theme) => emit(menu3, "ribbon-action", {
          type: "underlineColor",
          value,
          ...theme ? { theme } : {}
        }),
        { noneLabel: "Automatic" }
      ));
    },
    true
  ), control;
}
function listSplit(key) {
  let label2 = key === "bullet" ? "Bulleted list" : "Numbered list";
  return split(
    tool(label2, key === "bullet" ? "bullets" : "numbering", { type: "list", key }),
    key === "bullet" ? "Bullets options" : "Numbering options",
    [
      [key, label2],
      ...key === "bullet" ? [["picture", "Picture bullet..."]] : [],
      ["remove", "Remove list"]
    ],
    (value) => value === "picture" ? { type: "pictureBullet" } : { type: "list", key: value }
  );
}

// src/docx/ribbon-home.ts
var SHADINGS = [
  ["none", "No color"],
  ["#ffff00", "Yellow"],
  ["#00ff00", "Green"],
  ["#00ffff", "Cyan"],
  ["#ff00ff", "Magenta"],
  ["#ff0000", "Red"],
  ["#0000ff", "Blue"],
  ["#ffc000", "Gold"],
  ["#e36c09", "Orange"],
  ["#c0c0c0", "Light gray"],
  ["#808080", "Dark gray"]
], BORDER_PRESETS = [
  ["bottom", "Bottom border"],
  ["top", "Top border"],
  ["left", "Left border"],
  ["right", "Right border"],
  ["none", "No border"],
  ["all", "All borders"],
  ["outside", "Outside borders"],
  ["insideH", "Inside horizontal border"],
  ["insideV", "Inside vertical border"],
  ["horizontal", "Horizontal line"]
], FONT_COLORS = [
  ["#000000", "Black"],
  ["#c00000", "Red"],
  ["#e36c09", "Orange"],
  ["#ffc000", "Gold"],
  ["#70ad47", "Green"],
  ["#0070c0", "Blue"],
  ["#7030a0", "Purple"]
], HIGHLIGHTS = [
  ["none", "No highlight"],
  ["yellow", "Yellow"],
  ["green", "Green"],
  ["cyan", "Cyan"],
  ["magenta", "Magenta"],
  ["blue", "Blue"],
  ["red", "Red"],
  ["darkBlue", "Dark blue"],
  ["darkCyan", "Dark cyan"],
  ["darkGreen", "Dark green"],
  ["darkMagenta", "Dark magenta"],
  ["darkRed", "Dark red"],
  ["darkYellow", "Dark yellow"],
  ["darkGray", "Dark gray"],
  ["lightGray", "Light gray"],
  ["black", "Black"],
  ["white", "White"]
];
function buildHomePanel(panels) {
  let home = panels.get("Home");
  home.append(
    group(
      "Clipboard",
      pasteSplit(),
      stack(
        tool("Cut", "cut", { type: "clipboard", key: "cut" }, { inline: true }),
        tool("Copy", "copy", { type: "clipboard", key: "copy" }, { inline: true }),
        tool("Format painter", "formatPainter", { type: "formatPainter" }, { inline: true })
      )
    ),
    group(
      "Font",
      row(
        comboBox(
          "Font family",
          FONT_FAMILIES,
          parseFontFamily,
          (value) => ({ type: "font", key: "family", value }),
          { preview: true, className: "font-family-combo" }
        ),
        comboBox(
          "Font size",
          FONT_SIZES.map(String),
          (text) => {
            let size = parseFontSize(text);
            return size === null ? null : String(size);
          },
          (value) => ({ type: "font", key: "size", value }),
          { className: "font-size-combo" }
        ),
        tool("Grow font", "fontGrow", { type: "fontStep", direction: "grow" }),
        tool("Shrink font", "fontShrink", { type: "fontStep", direction: "shrink" }),
        menuSelect(
          "Change case",
          "changeCase",
          [
            ["sentence", "Sentence case"],
            ["lower", "lowercase"],
            ["upper", "UPPERCASE"],
            ["title", "Capitalize Each Word"],
            ["toggle", "tOGGLE cASE"]
          ],
          (value) => ({ type: "changeCase", value }),
          { compact: true, momentary: true }
        ),
        tool("Clear formatting", "clear", { type: "clear" })
      ),
      row(
        tool("Bold", "bold", { type: "format", key: "bold" }),
        tool("Italic", "italic", { type: "format", key: "italic" }),
        underlineSplit(),
        tool("Strikethrough", "strike", { type: "format", key: "strike" }),
        tool("Subscript", "subscript", { type: "format", key: "subscript" }),
        tool("Superscript", "superscript", { type: "format", key: "superscript" }),
        tool("Character border", "characterBorder", { type: "format", key: "characterBorder" }),
        colorSplit(
          "Text highlight",
          "highlight",
          HIGHLIGHTS,
          (value) => ({ type: "font", key: "highlight", value }),
          "yellow"
        ),
        colorSplit(
          "Font color",
          "fontColor",
          FONT_COLORS,
          (value, theme) => ({
            type: "font",
            key: "color",
            value,
            ...theme ? { theme } : {}
          }),
          "#c00000",
          {}
        )
      )
    )
  ), panels.get("Table Layout").append(
    group(
      "Rows & Columns",
      stack(
        tool(
          "Insert row above",
          "rowAbove",
          { type: "tableEdit", key: "rowBefore" },
          { inline: true }
        ),
        tool(
          "Insert row below",
          "rowBelow",
          { type: "tableEdit", key: "rowAfter" },
          { inline: true }
        ),
        tool("Delete row", "deleteRow", { type: "tableEdit", key: "deleteRow" }, { inline: true })
      ),
      stack(
        tool(
          "Insert column left",
          "columnLeft",
          { type: "tableEdit", key: "columnBefore" },
          { inline: true }
        ),
        tool(
          "Insert column right",
          "columnRight",
          { type: "tableEdit", key: "columnAfter" },
          { inline: true }
        ),
        tool(
          "Delete column",
          "deleteColumn",
          { type: "tableEdit", key: "deleteColumn" },
          { inline: true }
        )
      ),
      // Icon-only, as Word keeps Insert Cells, Delete Cells and Delete Table off the group's face
      // (its launcher and Delete menu): captions here would fold Cell Size at 1280 pixels.
      stack(
        tool("Insert cells", "insertCells", { type: "formatDialog", kind: "insertCells" }),
        tool("Delete cells", "deleteCells", { type: "formatDialog", kind: "deleteCells" }),
        tool("Delete table", "deleteTable", { type: "tableEdit", key: "deleteTable" })
      )
    ),
    // Word's Merge group: Merge Cells and Split Cells (Split Table is not supported).
    group(
      "Merge",
      stack(
        tool(
          "Merge cells",
          "mergeCells",
          { type: "tableEdit", key: "mergeCells" },
          { inline: true }
        ),
        tool(
          "Split cells",
          "splitCell",
          { type: "formatDialog", kind: "splitCells" },
          { inline: true }
        )
      )
    )
  ), home.append(
    group(
      "Paragraph",
      row(
        listSplit("bullet"),
        listSplit("number"),
        menuSelect(
          "Multilevel list",
          "multilevel",
          [
            ["multilevel", "1. 1.1. 1.1.1."],
            ["outline", "1. a) i."],
            ["headings", "1 Heading 1, 1.1 Heading 2"],
            ["article", "Article I. Heading 1, Section 1.1"],
            ["roman", "I. Heading 1, A. Heading 2"],
            ["define", "Define New Multilevel List\u2026"]
          ],
          (value) => value === "define" ? { type: "formatDialog", kind: "multilevelList" } : { type: "list", key: value },
          { compact: true, momentary: true }
        ),
        tool("Decrease list level", "outdent", { type: "list", key: "decreaseLevel" }),
        tool("Increase list level", "indent", { type: "list", key: "increaseLevel" }),
        tool("Remove list", "removeList", { type: "list", key: "remove" }),
        tool("Decrease indent", "outdent", { type: "paragraph", key: "indent", value: "decrease" }),
        tool("Increase indent", "indent", { type: "paragraph", key: "indent", value: "increase" }),
        menuSelect(
          "Sort",
          "sort",
          [
            ["ascending", "Sort A to Z"],
            ["descending", "Sort Z to A"]
          ],
          (value) => ({ type: "sort", order: value }),
          { compact: true, momentary: true }
        ),
        tool("Show paragraph marks", "paragraphMarks", { type: "showMarks" })
      ),
      row(
        tool("Align left", "alignLeft", { type: "align", value: "left" }),
        tool("Align center", "alignCenter", { type: "align", value: "center" }),
        tool("Align right", "alignRight", { type: "align", value: "right" }),
        tool("Justify", "justify", { type: "align", value: "justify" }),
        menuGallery(
          "Line spacing",
          "lineSpacing",
          "lineSpacing",
          lineSpacingOptions,
          (value) => ({ type: "paragraph", key: "lineSpacing", value }),
          {
            compact: true,
            commands: [
              {
                label: "Line Spacing Options\u2026",
                action: { type: "formatDialog", kind: "paragraph" }
              }
            ]
          }
        ),
        colorSplit(
          "Shading",
          "shading",
          SHADINGS,
          (value, theme) => ({ type: "shading", value, ...theme ? { theme } : {} }),
          "#ffff00",
          { noneLabel: "No Color" }
        ),
        menuGallery(
          "Borders",
          "borders",
          "borders",
          BORDER_PRESETS,
          (value) => ({ type: "borders", preset: value }),
          {
            compact: true,
            momentary: true,
            commands: [
              {
                label: "Borders and Shading\u2026",
                action: { type: "formatDialog", kind: "borders" }
              }
            ]
          }
        )
      )
    ),
    group(
      "Editing",
      stack(
        splitInline(
          tool("Find and replace", "find", { type: "search" }, { inline: true, caption: "Find" }),
          "Find options",
          [
            ["find", "Find"],
            ["goto", "Go to"]
          ],
          (value) => value === "goto" ? { type: "goTo" } : { type: "search" }
        ),
        tool("Replace", "replace", { type: "search", focus: "replace" }, { inline: true }),
        splitInline(
          tool(
            "Select all",
            "select",
            { type: "selectAll" },
            { inline: true, caption: "Select", name: "ribbon.name.selectAll" }
          ),
          "Select options",
          [
            ["all", "Select all"],
            ["objects", "Select objects"]
          ],
          (value) => value === "objects" ? { type: "selectObjects" } : { type: "selectAll" }
        )
      )
    )
  ), home.append(
    group(
      "Add-ins",
      tool("Add-ins", "addIns", { type: "officeAddIns", mode: "myAddIns" }, { large: true })
    )
  ), home.querySelector('[data-label="Font"]')?.append(launcher("Font settings", { type: "formatDialog", kind: "font" })), home.querySelector('[data-label="Paragraph"]')?.append(launcher("Paragraph settings", { type: "formatDialog", kind: "paragraph" }));
}
function buildParagraphSpacing() {
  return [
    group(
      "Indent",
      spinner("Indent left", (inches2) => ({ type: "indent", side: "left", inches: inches2 }), SPIN),
      spinner("Indent right", (inches2) => ({ type: "indent", side: "right", inches: inches2 }), SPIN)
    ),
    spacingGroup()
  ];
}
var SPIN = { min: 0, max: 22, step: 0.1 };
function spacingGroup() {
  return group(
    "Paragraph",
    row(
      menuSelect(
        "Spacing before",
        "spaceBefore",
        [
          ["inherit", "Before: style default"],
          ["0", "Before: no paragraph space"],
          ["120", "Before: 6 pt"],
          ["240", "Before: 12 pt"],
          ["360", "Before: 18 pt"]
        ],
        (value) => ({ type: "paragraph", key: "spacingBefore", value })
      ),
      menuSelect(
        "Spacing after",
        "spaceAfter",
        [
          ["inherit", "After: style default"],
          ["0", "After: no paragraph space"],
          ["120", "After: 6 pt"],
          ["240", "After: 12 pt"],
          ["360", "After: 18 pt"]
        ],
        (value) => ({ type: "paragraph", key: "spacingAfter", value })
      )
    )
  );
}

// src/docx/ribbon-native-tabs.ts
function buildNativeTabs(panels) {
  let design = panels.get("Design");
  design.append(
    group(
      "Document Formatting",
      designControl("Themes", "pageColor", "theme"),
      designControl("Colors", "fontColor", "colors"),
      designControl("Fonts", "changeCase", "fonts"),
      designControl("Paragraph spacing", "lineSpacing", "spacing"),
      designControl("Effects", "formatPainter", "effects"),
      designControl("Set as Default", "accept", "default")
    )
  );
  let background = panels.get("Layout").querySelector('[data-label="Page background"]');
  background && design.append(background), buildReferences(panels.get("References"));
  let help = tool("Help", "help", { type: "help" }, { large: true });
  panels.get("Help").append(group("Help", help));
}

// src/docx/ribbon-keytips.ts
var WORD_KEYS = {
  Paste: "V",
  Cut: "X",
  Copy: "C",
  "Format painter": "FP",
  "Font family": "FF",
  "Font size": "FS",
  "Grow font": "FG",
  "Shrink font": "FK",
  "Change case": "AA",
  "Clear formatting": "E",
  Bold: "1",
  Italic: "2",
  Underline: "3",
  Strikethrough: "4",
  Subscript: "5",
  Superscript: "6",
  "Text highlight": "I",
  "Font color": "FC",
  "Bulleted list": "U",
  "Numbered list": "N",
  "Decrease indent": "AO",
  "Increase indent": "AI",
  Sort: "SO",
  "Show paragraph marks": "8",
  "Align left": "AL",
  "Align center": "AC",
  "Align right": "AR",
  Justify: "AJ",
  "Line spacing": "K",
  Shading: "H",
  Borders: "B",
  "Find and replace": "FD",
  Replace: "R",
  "Select all": "SL",
  "Table Design": "T",
  "Table Layout": "L",
  Pictures: "P",
  Link: "K",
  Bookmark: "K",
  Header: "H",
  Footer: "O",
  "Page number": "NU",
  Position: "PO",
  "Selection Pane": "SP",
  "Alt Text": "AT",
  Margins: "M",
  "Page size": "SZ",
  Orientation: "O",
  Columns: "J",
  "Table of contents": "T",
  "Update table": "U",
  Footnote: "F",
  Endnote: "E",
  Spelling: "C",
  "Word count": "W",
  "Track changes": "G",
  Zoom: "Q"
}, nameOf = (el) => el.dataset.localearialabel ?? el.getAttribute("aria-label") ?? "";
function targetOf(el) {
  let wrapper = el.closest(".ribbon-menu, .ribbon-combo") ?? el;
  if (!wrapper.getClientRects().length) return null;
  let label2 = nameOf(el);
  if (!label2) return null;
  let activate = () => {
    if (el instanceof HTMLSelectElement && !wrapper.classList.contains("ribbon-menu-gallery")) {
      el.focus();
      try {
        el.showPicker?.();
      } catch {
      }
    } else el instanceof HTMLInputElement ? el.focus() : wrapper.click();
  };
  return { key: WORD_KEYS[label2] ?? "", element: wrapper, activate };
}
function collectKeyTips(panel) {
  let seen = /* @__PURE__ */ new Set(), targets = [], controls = panel.querySelectorAll(
    "button[aria-label]:not(.ribbon-launcher):not([data-split-caret]):not(.ribbon-combo-caret):not(.style-tile), select[aria-label], .ribbon-combo input[aria-label], button.ribbon-overflow-button"
  );
  for (let control of controls) {
    let target = targetOf(control);
    !target || seen.has(target.element) || (seen.add(target.element), targets.push(target));
  }
  return assignKeyTips(
    targets,
    (target) => nameOf(target.element.querySelector("[aria-label]") ?? target.element)
  ), targets;
}
function showCommandTips(root, panel, onDone) {
  return runKeyTips(root, collectKeyTips(panel), onDone, "dve-keytip dve-keytip-command");
}

// src/docx/ribbon-behavior.ts
var KEY_TIPS = {
  home: "H",
  insert: "N",
  design: "G",
  layout: "P",
  references: "S",
  mailings: "M",
  review: "R",
  view: "W",
  help: "Y",
  "table-design": "T",
  "table-layout": "L",
  "header-footer": "J"
}, BADGE_STYLE = "position:absolute;bottom:-2px;left:50%;z-index:70;transform:translateX(-50%);min-width:16px;padding:1px 4px;border:1px solid var(--office-border,#ccc);border-radius:3px;background:#1f1f1f;color:#fff;font:600 11px/14px 'Segoe UI',Arial,sans-serif;text-align:center;pointer-events:none";
function attachRibbonBehavior(root) {
  root.toggleAttribute("collapsible", true);
  let hideTips;
  root.addEventListener("dve-keytips", () => {
    hideTips?.();
    let badges = [
      ...fileButton(root) ? [{ tab: fileButton(root), key: "F", panel: void 0 }] : [],
      ...tabButtons(root).map((tab) => ({
        tab,
        key: KEY_TIPS[tab.dataset.tab ?? ""],
        panel: tab.dataset.tab
      }))
    ].flatMap(({ tab, key, panel }) => {
      if (!key) return [];
      let badge = document.createElement("span");
      return badge.className = "dve-keytip", badge.style.cssText = BADGE_STYLE, badge.textContent = key, badge.setAttribute("aria-hidden", "true"), tab.append(badge), [{ badge, key, tab, panel }];
    }), stop = () => {
      for (let { badge } of badges) badge.remove();
      root.removeEventListener("keydown", onKey, true), root.removeEventListener("pointerdown", stop, true), root.removeEventListener("focusout", onFocusOut), hideTips = void 0;
    }, onKey = (event) => {
      if (event.key === "Alt" || event.key === "Shift") return;
      let match = badges.find(({ key }) => key === event.key.toUpperCase());
      if (stop(), !match || event.ctrlKey || event.metaKey) return;
      event.preventDefault(), event.stopPropagation(), match.tab.click(), match.tab.focus();
      let panel = match.panel ? panelOf(root, match.panel) : null;
      panel && showCommandTips(root, panel, () => match.tab.focus());
    }, onFocusOut = (event) => {
      (!event.relatedTarget || !root.contains(event.relatedTarget)) && stop();
    };
    root.addEventListener("keydown", onKey, true), root.addEventListener("pointerdown", stop, true), root.addEventListener("focusout", onFocusOut), hideTips = stop;
  });
}

// src/docx/insert-text-commands.ts
var SYMBOLS = [
  "\xA9",
  "\xAE",
  "\u2122",
  "\xA7",
  "\xB6",
  "\u2020",
  "\u2021",
  "\u2022",
  "\u2026",
  "\u2013",
  "\u2014",
  "\xB0",
  "\xB1",
  "\xD7",
  "\xF7",
  "\u2260",
  "\u2264",
  "\u2265",
  "\u221E",
  "\u20AC",
  "\xA3",
  "\xA5",
  "\u2190",
  "\u2192",
  "\u2191",
  "\u2193",
  "\u2713"
];
function formatDateTime(format, locale, now = /* @__PURE__ */ new Date()) {
  let options = {
    long: { dateStyle: "long" },
    short: { dateStyle: "short" },
    time: { timeStyle: "short" },
    datetime: { dateStyle: "medium", timeStyle: "short" }
  };
  try {
    return new Intl.DateTimeFormat(locale, options[format]).format(now);
  } catch {
    return new Intl.DateTimeFormat("en", options[format]).format(now);
  }
}
function insertPlainText(view, text) {
  return !view.editable || !text ? false : (view.dispatch(view.state.tr.insertText(text).scrollIntoView()), true);
}

// src/docx/insert-ribbon.ts
var PAGE_NUMBER_OPTIONS = [
  ["top:left", "Top left"],
  ["top:center", "Top center"],
  ["top:right", "Top right"],
  ["bottom:left", "Bottom left"],
  ["bottom:center", "Bottom center"],
  ["bottom:right", "Bottom right"],
  ["top:left:pageOfTotal", "Top left - Page X of Y"],
  ["top:center:pageOfTotal", "Top center - Page X of Y"],
  ["top:right:pageOfTotal", "Top right - Page X of Y"],
  ["bottom:left:pageOfTotal", "Bottom left - Page X of Y"],
  ["bottom:center:pageOfTotal", "Bottom center - Page X of Y"],
  ["bottom:right:pageOfTotal", "Bottom right - Page X of Y"]
];
function buildInsertGroups() {
  let screenshot = menuSelect(
    "Screenshot",
    "picture",
    [
      ["full", "Screenshot"],
      ["clip", "Screen Clipping"]
    ],
    (value) => ({ type: "insertScreenshot", clip: value === "clip" }),
    { momentary: true }
  ), captureSelect = screenshot.querySelector("select");
  return captureSelect && !canCaptureDisplay() && (captureSelect.disabled = true, captureSelect.dataset.unavailable = ""), [
    group(
      "Pages",
      tool("Cover page", "coverPage", { type: "coverPage" }, { large: true }),
      tool("Blank page", "blankPage", { type: "blankPage" }, { large: true }),
      tool(
        "Insert page break",
        "pageBreak",
        { type: "insertBreak", kind: "page" },
        { large: true, caption: "Page break" }
      )
    ),
    group(
      "Tables",
      tool("Insert table", "table", { type: "tablePicker" }, { large: true, caption: "Table" })
    ),
    group(
      "Illustrations",
      tool(
        "Insert picture",
        "picture",
        { type: "insertPicture" },
        { large: true, caption: "Pictures", name: "ribbon.name.insertPictures" }
      ),
      screenshot,
      tool("Icons", "insertIcon", { type: "insertIcon" }, { large: true }),
      tool(
        "3D Models",
        "insertModel3d",
        { type: "insertLocalDrawing", kind: "model3d" },
        { large: true }
      ),
      tool("Shapes", "shapes", { type: "shapePicker" }, { large: true }),
      stack(
        tool(
          "Insert chart",
          "chart",
          { type: "formatDialog", kind: "insertChart" },
          { inline: true, caption: "Chart" }
        ),
        tool(
          "Insert SmartArt",
          "smartArt",
          { type: "insertSmartArt" },
          { inline: true, caption: "SmartArt" }
        ),
        tool(
          "Format picture",
          "formatPicture",
          { type: "formatPicture" },
          { inline: true, caption: "Format", name: "ribbon.name.formatPicture" }
        )
      )
    ),
    group(
      "Add-ins",
      tool("Get Add-ins", "addIns", { type: "officeAddIns", mode: "getAddIns" }, { large: true }),
      tool("My Add-ins", "addIns", { type: "officeAddIns", mode: "myAddIns" }, { large: true })
    ),
    group(
      "Media",
      tool("Online Video", "picture", null, {
        large: true,
        unavailableReason: "Inserting online video is not supported"
      })
    ),
    group(
      "Links",
      tool("Insert link", "link", { type: "link" }, { large: true, caption: "Link" }),
      tool("Bookmark", "bookmark", { type: "formatDialog", kind: "bookmark" }, { large: true })
    ),
    group(
      "Comments",
      tool(
        "Add comment",
        "comment",
        { type: "comments", key: "add" },
        {
          large: true,
          caption: "Comment"
        }
      )
    ),
    group(
      "Header & Footer",
      menuSelect(
        "Header",
        "header",
        [
          ["blank", "Blank"],
          ["first", "Blank first page"],
          ["even", "Blank even pages"]
        ],
        (value) => ({
          type: "headerFooter",
          kind: "header",
          slot: value === "blank" ? "default" : value
        }),
        {
          momentary: true
        }
      ),
      menuSelect(
        "Footer",
        "footer",
        [
          ["blank", "Blank"],
          ["first", "Blank first page"],
          ["even", "Blank even pages"]
        ],
        (value) => ({
          type: "headerFooter",
          kind: "footer",
          slot: value === "blank" ? "default" : value
        }),
        {
          momentary: true
        }
      ),
      menuGallery(
        "Page number",
        "pageNumberIcon",
        "pageNumber",
        PAGE_NUMBER_OPTIONS,
        (value) => {
          let [position, align, style = "plain"] = value.split(":");
          return { type: "pageNumber", position, align, style };
        },
        { momentary: true }
      )
    ),
    group(
      "Text",
      stack(
        tool(
          "Object",
          "insertObject",
          { type: "insertLocalDrawing", kind: "object" },
          { inline: true }
        ),
        tool(
          "WordArt",
          "insertWordArt",
          { type: "insertWordArt" },
          { inline: true, caption: "WordArt" }
        ),
        tool(
          "Text box",
          "textBox",
          { type: "formatDialog", kind: "textBox" },
          { inline: true, caption: "Text Box" }
        )
      ),
      stack(
        menuSelect(
          "Drop cap",
          "dropCap",
          [
            ["none", "None"],
            ["drop", "Dropped"],
            ["margin", "In margin"],
            ["options", "Drop Cap Options\u2026"]
          ],
          (value) => value === "options" ? { type: "formatDialog", kind: "dropCap" } : { type: "dropCap", value },
          { momentary: true, inline: true }
        ),
        menuSelect(
          "Content control",
          "contentControl",
          [
            ["richText", "Rich text"],
            ["text", "Plain text"],
            ["checkbox", "Check box"],
            ["dropDownList", "Drop-down list"],
            ["comboBox", "Combo box"],
            ["date", "Date picker"],
            ["properties", "Properties\u2026"]
          ],
          (value) => value === "properties" ? { type: "formatDialog", kind: "contentControl" } : { type: "insertContentControl", value },
          { momentary: true, inline: true }
        ),
        menuSelect(
          "Date and time",
          "dateTime",
          [
            ["long", "long"],
            ["short", "short"],
            ["time", "time"],
            ["datetime", "datetime"]
          ],
          (value) => ({ type: "insertDateTime", value }),
          { momentary: true, inline: true }
        )
      )
    ),
    group(
      "Symbols",
      equationSplit(),
      menuSelect(
        "Symbol",
        "symbol",
        [...SYMBOLS.map((symbol) => [symbol, symbol]), ["more", "More Symbols\u2026"]],
        (value) => value === "more" ? { type: "openSymbolGallery" } : { type: "insertSymbol", value },
        { momentary: true }
      )
    )
  ];
}
function languageMarkAttrs(mark, key, value) {
  let attrs = {
    language: mark?.attrs.language ?? null,
    eastAsiaLanguage: mark?.attrs.eastAsiaLanguage ?? null,
    bidiLanguage: mark?.attrs.bidiLanguage ?? null
  };
  return attrs[key] = value || null, attrs;
}
function applyLanguage(view, key, value) {
  let tag = value.trim();
  if (tag && !isValidLanguageTag(tag)) return;
  let { state } = view, type = schema.marks.language;
  if (state.selection.empty) {
    let marks = state.storedMarks || state.selection.$from.marks(), existing = marks.find((mark) => mark.type === type), attrs = languageMarkAttrs(existing, key, tag), next = Object.values(attrs).some(Boolean) ? type.create(attrs) : void 0;
    view.dispatch(
      state.tr.setStoredMarks([
        ...marks.filter((mark) => mark.type !== type),
        ...next ? [next] : []
      ])
    );
    return;
  }
  let transaction = state.tr;
  state.doc.nodesBetween(state.selection.from, state.selection.to, (node, pos) => {
    if (!node.isText) return;
    let start = Math.max(pos, state.selection.from), end = Math.min(pos + node.nodeSize, state.selection.to), existing = node.marks.find((mark) => mark.type === type), attrs = languageMarkAttrs(existing, key, tag), next = Object.values(attrs).some(Boolean) ? type.create(attrs) : void 0;
    transaction = transaction.removeMark(start, end, type), next && (transaction = transaction.addMark(start, end, next));
  }), view.dispatch(closeHistory(transaction));
}
function applyRunRtl(view, value) {
  let { state } = view, type = schema.marks.runRtl, mark = value === "inherit" ? void 0 : type.create({ value: value === "on" });
  if (state.selection.empty) {
    let marks = state.storedMarks || state.selection.$from.marks();
    view.dispatch(
      state.tr.setStoredMarks([
        ...marks.filter((item) => item.type !== type),
        ...mark ? [mark] : []
      ])
    );
    return;
  }
  let transaction = state.tr.removeMark(state.selection.from, state.selection.to, type);
  view.dispatch(
    closeHistory(
      mark ? transaction.addMark(state.selection.from, state.selection.to, mark) : transaction
    )
  );
}
function applyDirection(view, value) {
  let { state } = view, positions2 = [];
  state.doc.nodesBetween(state.selection.from, state.selection.to, (node, pos) => {
    node.type.name === "paragraph" && positions2.push(pos);
  }), !positions2.length && state.selection.$from.parent.type.name === "paragraph" && positions2.push(state.selection.$from.before());
  let transaction = state.tr;
  for (let pos of positions2) {
    let node = transaction.doc.nodeAt(pos);
    node && (transaction = transaction.setNodeMarkup(pos, void 0, {
      ...node.attrs,
      direction: value === "inherit" ? null : value
    }));
  }
  transaction.docChanged && view.dispatch(closeHistory(transaction).scrollIntoView());
}
function applyMultilingualAction(view, action2) {
  view.editable && (action2.type === "language" ? applyLanguage(view, action2.key, action2.value) : action2.type === "runRtl" ? applyRunRtl(view, action2.value) : applyDirection(view, action2.value));
}

// src/docx/multilingual-ribbon.ts
var languageOptions = [
  ["", "Inherit"],
  ["en-US", "English (United States)"],
  ["en-GB", "English (United Kingdom)"],
  ["ar-SA", "Arabic (Saudi Arabia)"],
  ["he-IL", "Hebrew (Israel)"],
  ["ja-JP", "Japanese (Japan)"],
  ["zh-CN", "Chinese (Simplified)"],
  ["zh-TW", "Chinese (Traditional)"],
  ["ko-KR", "Korean (Korea)"],
  ["fr-FR", "French (France)"],
  ["de-DE", "German (Germany)"],
  ["es-ES", "Spanish (Spain)"],
  ["hi-IN", "Hindi (India)"],
  ["ru-RU", "Russian (Russia)"]
];
function emit2(control, detail) {
  emit(control, "ribbon-action", detail);
}
function languageControl(label2, key) {
  let wrapper = document.createElement("label");
  wrapper.className = "multilingual-language-control";
  let visibleLabel = document.createElement("span");
  visibleLabel.textContent = label2;
  let select = document.createElement("select");
  select.setAttribute("aria-label", label2);
  for (let [value, text] of languageOptions) {
    let option = document.createElement("option");
    option.value = value, option.textContent = text, value && (option.dataset.languageTag = value), select.append(option);
  }
  select.addEventListener("change", () => {
    let input = wrapper.querySelector("input");
    input.value = "", input.setCustomValidity(""), emit2(wrapper, { type: "language", key, value: select.value });
  });
  let custom = document.createElement("input");
  return custom.type = "text", custom.autocomplete = "off", custom.spellcheck = false, custom.placeholder = "Custom BCP 47 tag", custom.setAttribute("aria-label", `Custom ${label2.toLowerCase()} tag`), custom.addEventListener("change", () => {
    let value = custom.value.trim();
    if (value && !isValidLanguageTag(value)) {
      custom.setCustomValidity(
        translate(localeOf(custom), "Enter a BCP 47 language tag, such as en-US or ar-SA.")
      ), custom.reportValidity();
      return;
    }
    custom.setCustomValidity(""), select.value = "", emit2(wrapper, { type: "language", key, value });
  }), wrapper.append(visibleLabel, select, custom), wrapper;
}
function createMultilingualControls(locale = "en") {
  let group3 = document.createElement("div");
  group3.className = "ribbon-group multilingual-controls";
  let direction = document.createElement("select");
  direction.setAttribute("aria-label", "Paragraph direction");
  let directionOptions = [
    ["inherit", "Direction: inherit"],
    ["ltr", "Left to right"],
    ["rtl", "Right to left"]
  ];
  for (let [value, label2] of directionOptions) {
    let option = document.createElement("option");
    option.value = value, option.textContent = label2, direction.append(option);
  }
  direction.addEventListener(
    "change",
    () => emit2(group3, {
      type: "paragraphDirection",
      value: direction.value
    })
  );
  let runDirection = document.createElement("select");
  runDirection.setAttribute("aria-label", "Run direction");
  let runDirectionOptions = [
    ["inherit", "Run direction: inherit"],
    ["on", "Run right to left"],
    ["off", "Run explicit non-RTL"]
  ];
  for (let [value, label2] of runDirectionOptions) {
    let option = document.createElement("option");
    option.value = value, option.textContent = label2, runDirection.append(option);
  }
  runDirection.addEventListener(
    "change",
    () => emit2(group3, { type: "runRtl", value: runDirection.value })
  ), group3.append(
    direction,
    languageControl("Text language", "language"),
    languageControl("East Asian language", "eastAsiaLanguage"),
    languageControl("Complex script language", "bidiLanguage"),
    runDirection
  );
  let note = document.createElement("span");
  return note.className = "multilingual-note", note.textContent = "Language tags annotate text; they do not translate or spell-check it.", group3.append(note), localizeElement(group3, normalizeEditorLocale(locale)), group3;
}
function selectedTextMarks(state) {
  if (state.selection.empty) return [state.storedMarks || state.selection.$from.marks()];
  let marks = [];
  return state.doc.nodesBetween(state.selection.from, state.selection.to, (node) => {
    node.isText && marks.push(node.marks);
  }), marks.length ? marks : [state.storedMarks || state.selection.$from.marks()];
}
function commonValue(values) {
  let distinct = [...new Set(values)];
  return distinct.length === 1 ? distinct[0] ?? null : "mixed";
}
function setSelectValue(select, value) {
  if (!select) return;
  let option = [...select.options].find((entry) => entry.value === value);
  option || (option = document.createElement("option"), option.value = value, option.textContent = value === "mixed" ? "Mixed" : value, select.append(option)), select.value = value;
}
function syncMultilingualControls(toolbar, state) {
  let paragraphs = [];
  state.selection.empty ? paragraphs.push(String(state.selection.$from.parent.attrs.direction ?? "inherit")) : state.doc.nodesBetween(state.selection.from, state.selection.to, (node) => {
    node.type.name === "paragraph" && paragraphs.push(String(node.attrs.direction ?? "inherit"));
  }), setSelectValue(
    findLocalizedControl(toolbar, "Paragraph direction"),
    commonValue(paragraphs.length ? paragraphs : ["inherit"])
  );
  let marks = selectedTextMarks(state), languageKeys = [
    ["language", "Text language"],
    ["eastAsiaLanguage", "East Asian language"],
    ["bidiLanguage", "Complex script language"]
  ];
  for (let [key, label2] of languageKeys) {
    let values = marks.map((items) => items.find((item) => item.type === schema.marks.language)?.attrs[key] ?? null), value = commonValue(values);
    setSelectValue(
      findLocalizedControl(toolbar, label2),
      value === "mixed" ? "mixed" : value ?? ""
    );
    let input = findLocalizedControl(
      toolbar,
      `Custom ${label2.toLowerCase()} tag`
    );
    input && (input.value = value && value !== "mixed" ? value : "");
  }
  let rtlValues = marks.map((items) => {
    let mark = items.find((item) => item.type === schema.marks.runRtl);
    return mark ? mark.attrs.value ? "on" : "off" : "inherit";
  }), rtl = commonValue(rtlValues);
  setSelectValue(
    findLocalizedControl(toolbar, "Run direction"),
    rtl ?? "inherit"
  );
}
var DEFAULT_REVIEW_MARKUP = { formatting: true, hiddenAuthors: [] };
function paragraphBalloons(paragraph, model, markup) {
  if (!markup.formatting) return [];
  let shown2 = (author) => !markup.hiddenAuthors.includes(author ?? ""), lines2 = [], own = paragraphFormattingRevision(paragraph);
  if (own && shown2(own.author)) {
    let items = describeParagraphFormatChange(
      paragraphFromAttrs(paragraph.attrs, String(paragraph.attrs.id ?? ""), []),
      model ?? {}
    );
    items?.length && lines2.push(formatChangeText(items));
  }
  let numbering = paragraph.attrs.numberingRevision;
  return numbering && shown2(numbering.author) && lines2.push(NUMBERING_CHANGE_TEXT), paragraph.forEach((child) => {
    let run = child.isInline ? inlineNodeRun(child) : void 0, revision = run?.formatRevision ?? (run?.revision?.kind === "formatChange" ? run.revision : void 0);
    if (!run || !revision || !shown2(revision.author)) return;
    let items = describeRunFormatChange(run, model ?? {}), text = items?.length ? formatChangeText(items) : void 0;
    text && lines2.at(-1) !== text && lines2.push(text);
  }), lines2;
}
function tableBalloon(table, markup) {
  let revision = tablePropertyRevisionOf(table);
  return revision && markup.formatting && !markup.hiddenAuthors.includes(revision.author) ? "Formatted Table" : void 0;
}
function cellBalloon(cell, markup) {
  let revision = cellMarkOf(cell);
  return revision && isCellRevisionKind(revision.kind) && !markup.hiddenAuthors.includes(revision.author) ? CELL_REVISION_TEXT[revision.kind] : void 0;
}
function balloonElement(lines2) {
  let balloon = document.createElement("span");
  return balloon.className = "dve-format-balloon", balloon.contentEditable = "false", balloon.setAttribute("aria-hidden", "true"), balloon.textContent = lines2.join(`
`), balloon.title = lines2.join(`
`), balloon;
}

// src/docx/review-markup-controls.ts
var ALL_REVIEWERS = "all-reviewers", AUTHOR = "author:";
function createShowMarkupMenu() {
  let menu3 = menuSelect(
    "Show markup",
    "markup",
    [
      ["formatting", "Formatting"],
      [ALL_REVIEWERS, "All reviewers"]
    ],
    (value) => ({ type: "reviewMarkup", value }),
    { momentary: true }
  );
  return menu3.querySelector("select")?.setAttribute("data-review-markup-control", ""), menu3;
}
function createResolveMenu(mode) {
  let accept = mode === "accept";
  return menuSelect(
    accept ? "Accept options" : "Reject options",
    accept ? "accept" : "reject",
    accept ? [
      ["acceptShown", "Accept all changes shown"],
      ["acceptFormatting", "Accept all formatting"]
    ] : [
      ["rejectShown", "Reject all changes shown"],
      ["rejectFormatting", "Reject all formatting"]
    ],
    (value) => ({
      type: "review",
      key: value
    }),
    { momentary: true, compact: true }
  );
}
function toggleReviewMarkup(markup, value, authors) {
  if (value === "formatting") return { ...markup, formatting: !markup.formatting };
  if (value === ALL_REVIEWERS)
    return { ...markup, hiddenAuthors: markup.hiddenAuthors.length ? [] : [...authors] };
  if (!value.startsWith(AUTHOR)) return markup;
  let author = value.slice(AUTHOR.length), hidden = markup.hiddenAuthors.includes(author) ? markup.hiddenAuthors.filter((name) => name !== author) : [...markup.hiddenAuthors, author];
  return { ...markup, hiddenAuthors: hidden };
}
var reviewersOf = (view) => [
  ...new Set(collectRevisionRanges(view.state.doc).map((range) => range.author))
];
function shownChanges(markup, authors) {
  return {
    ...markup.hiddenAuthors.length && {
      authors: authors.filter((author) => !markup.hiddenAuthors.includes(author))
    },
    ...!markup.formatting && { formatting: false }
  };
}
function syncShowMarkupMenu(toolbar, authors, markup = DEFAULT_REVIEW_MARKUP) {
  let select = toolbar.querySelector("[data-review-markup-control]");
  if (!select) return;
  let listed = [...select.options].filter((option) => option.value.startsWith(AUTHOR));
  if (listed.map((option) => option.value.slice(AUTHOR.length)).join(`
`) !== authors.join(`
`)) {
    listed.forEach((option) => option.remove());
    for (let author of authors) {
      let option = document.createElement("option");
      option.value = `${AUTHOR}${author}`, option.textContent = author, select.append(option);
    }
  }
  for (let option of select.options) {
    let shown2 = option.value === "formatting" ? markup.formatting : option.value === ALL_REVIEWERS ? !markup.hiddenAuthors.length : !markup.hiddenAuthors.includes(option.value.slice(AUTHOR.length));
    option.dataset.checked = String(shown2), option.label = `${shown2 ? "\u2713 " : "\u2003"}${option.textContent ?? ""}`;
  }
  select.selectedIndex = -1;
}

// src/docx/review-ribbon.ts
var big = { large: true };
function group2(label2, ...children) {
  let el = document.createElement("div");
  return el.className = "ribbon-group", el.dataset.label = label2, el.dataset.caption = label2, el.setAttribute("role", "group"), el.setAttribute("aria-label", `${label2} controls`), el.append(...children), el;
}
function createReviewControls() {
  let displayMode = menuSelect(
    "Display for review",
    "markup",
    [
      ["all", "All markup"],
      ["simple", "Simple markup"],
      ["final", "No markup"],
      ["original", "Original"]
    ],
    (value) => ({ type: "reviewDisplay", value: normalizeReviewDisplay(value) })
  );
  displayMode.querySelector("select")?.setAttribute("data-review-display-control", "");
  let tracking = group2(
    "Tracking",
    tool("Track changes", "track", { type: "review", key: "trackChanges" }, big),
    displayMode,
    createShowMarkupMenu()
  );
  tracking.append(launcher("Tracking options", { type: "formatDialog", kind: "tracking" }));
  let changes = group2(
    "Changes",
    tool("Accept", "accept", { type: "review", key: "acceptOne" }, big),
    tool("Reject", "reject", { type: "review", key: "rejectOne" }, big),
    tool("Previous change", "previous", { type: "review", key: "previous" }, big),
    tool("Next change", "next", { type: "review", key: "next" }, big),
    tool("Accept all", "acceptAll", { type: "review", key: "acceptAll" }, big),
    createResolveMenu("accept"),
    tool("Reject all", "rejectAll", { type: "review", key: "rejectAll" }, big),
    createResolveMenu("reject")
  ), comments = group2(
    "Comments",
    tool("Add comment", "comment", { type: "comments", key: "add" }, big),
    tool("Delete comment", "deleteComment", { type: "comments", key: "delete" }, big),
    tool("Previous comment", "previous", { type: "comments", key: "previous" }, big),
    tool("Next comment", "next", { type: "comments", key: "next" }, big),
    tool("Comments", "comments", { type: "comments", key: "toggle" }, big)
  ), protect = group2(
    "Protect",
    tool("Restrict editing", "protect", { type: "formatDialog", kind: "restrictEditing" }, big)
  ), compare = group2("Compare", tool("Compare", "compare", { type: "compareDocuments" }, big));
  return [tracking, changes, comments, compare, protect];
}
var TOC_OPTIONS = [
  ["3", "Table of contents, levels 1 to 3"],
  ["2", "Table of contents, levels 1 to 2"],
  ["5", "Table of contents, levels 1 to 5"],
  ["remove", "Remove table of contents"]
], FIGURE_OPTIONS = [
  ["Figure", "Table of figures: Figure"],
  ["Table", "Table of figures: Table"],
  ["Equation", "Table of figures: Equation"],
  ["update", "Update table of figures"]
], ADD_TEXT_OPTIONS = [
  ["1", "Level 1"],
  ["2", "Level 2"],
  ["3", "Level 3"],
  ["0", "Do not show in table of contents"]
];
function buildOtherPanels(panels) {
  let languageControls = createMultilingualControls();
  languageControls.setAttribute("role", "group"), languageControls.setAttribute("aria-label", "Language"), languageControls.dataset.label = "Language", panels.get("Review").append(
    group(
      "Proofing",
      tool("Spelling", "spelling", { type: "spelling" }, { large: true }),
      tool("Word count", "wordCount", { type: "wordCount" }, { large: true }),
      tool("Read aloud", "readAloud", { type: "readAloud" }, { large: true })
    ),
    ...createReviewControls(),
    languageControls
  ), panels.get("Insert").append(...buildInsertGroups()), panels.get("References").append(
    group(
      "Table of Contents",
      menuSelect(
        "Insert table of contents",
        "toc",
        TOC_OPTIONS,
        (value) => value === "remove" ? { type: "toc", key: "remove" } : { type: "toc", key: "insert", levels: Number(value) },
        { momentary: true }
      ),
      menuSelect(
        "Add text",
        "addText",
        ADD_TEXT_OPTIONS,
        (value) => ({ type: "addText", level: Number(value) }),
        { momentary: true }
      ),
      tool(
        "Update table of contents",
        "updateTable",
        { type: "toc", key: "update" },
        { large: true, caption: "Update Table", name: "ribbon.name.updateToc" }
      )
    ),
    group(
      "Captions",
      tool("Insert caption", "caption", { type: "formatDialog", kind: "caption" }, { large: true }),
      tool(
        "Cross-reference",
        "crossReference",
        { type: "formatDialog", kind: "crossReference" },
        { large: true }
      ),
      menuSelect(
        "Insert table of figures",
        "toc",
        FIGURE_OPTIONS,
        (value) => value === "update" ? { type: "toc", key: "updateFigures" } : { type: "toc", key: "figures", label: value },
        { momentary: true }
      ),
      tool(
        "Update fields",
        "updateTable",
        { type: "toc", key: "fields" },
        { large: true, caption: "Update Fields" }
      )
    ),
    group(
      "Footnotes",
      tool(
        "Insert footnote",
        "footnote",
        { type: "insertNote", kind: "footnote" },
        { large: true, caption: "Footnote" }
      ),
      tool(
        "Insert endnote",
        "endnote",
        { type: "insertNote", kind: "endnote" },
        { large: true, caption: "Endnote" }
      ),
      tool(
        "Convert notes",
        "convertNotes",
        { type: "formatDialog", kind: "convertNotes" },
        { inline: true, caption: "Convert Notes\u2026" }
      )
    )
  ), panels.get("Layout").append(
    group(
      "Page setup",
      menuGallery(
        "Margins",
        "margins",
        "margins",
        [
          ["normal", "Normal"],
          ["narrow", "Narrow"],
          ["moderate", "Moderate"],
          ["wide", "Wide"]
        ],
        (value) => ({ type: "page", key: "margin", value }),
        {
          commands: [
            { label: "Custom Margins\u2026", action: { type: "formatDialog", kind: "pageSetup" } }
          ]
        }
      ),
      menuGallery("Page size", "pageSize", "size", PAGE_SIZE_OPTIONS, (value) => ({
        type: "page",
        key: "size",
        value
      })),
      menuGallery(
        "Orientation",
        "orientation",
        "orientation",
        [
          ["portrait", "Portrait"],
          ["landscape", "Landscape"]
        ],
        (value) => ({ type: "page", key: "orientation", value })
      ),
      menuGallery(
        "Vertical alignment",
        "verticalAlign",
        "verticalAlign",
        [
          ["top", "Top"],
          ["center", "Center"],
          ["both", "Justified"],
          ["bottom", "Bottom"]
        ],
        (value) => ({ type: "page", key: "verticalAlign", value })
      ),
      menuSelect(
        "Hyphenation",
        "hyphenation",
        [
          ["none", "None"],
          ["auto", "Automatic"]
        ],
        (value) => ({ type: "hyphenation", value })
      ),
      menuSelect(
        "Line numbers",
        "lineNumbers",
        [
          ["none", "None"],
          ["continuous", "Continuous"],
          ["newPage", "Restart Each Page"],
          ["newSection", "Restart Each Section"],
          ["suppress", "Suppress for Current Paragraph"],
          ["options", "Line Numbering Options\u2026"]
        ],
        (value) => value === "options" ? { type: "formatDialog", kind: "lineNumbers" } : value === "suppress" ? { type: "suppressLineNumbers" } : { type: "page", key: "lineNumbers", value }
      ),
      menuGallery(
        "Columns",
        "columns",
        "columns",
        [
          ["1", "One column"],
          ["2", "Two columns"],
          ["3", "Three columns"],
          ["left", "Left"],
          ["right", "Right"]
        ],
        (value) => ({ type: "page", key: "columns", value }),
        {
          commands: [{ label: "More Columns\u2026", action: { type: "formatDialog", kind: "columns" } }]
        }
      )
    ),
    group(
      "Page numbers",
      menuSelect(
        "Page number format",
        "pageNumber",
        [
          ["decimal", "1, 2, 3"],
          ["lowerRoman", "i, ii, iii"],
          ["upperRoman", "I, II, III"],
          ["lowerLetter", "a, b, c"],
          ["upperLetter", "A, B, C"]
        ],
        (value) => ({ type: "page", key: "numberFormat", value })
      ),
      menuSelect(
        "Page numbering",
        "numbering2",
        [
          ["continue", "Continue from previous section"],
          ["restart", "Start at 1"]
        ],
        (value) => ({ type: "page", key: "numberStart", value })
      ),
      stack(
        tool(
          "Different first page",
          "firstPage",
          { type: "page", key: "titlePage", value: "toggle" },
          { inline: true }
        ),
        tool(
          "Different odd and even pages",
          "oddEven",
          { type: "evenOddHeaders" },
          {
            inline: true,
            caption: "Different odd & even pages",
            name: "Different odd & even pages"
          }
        )
      )
    ),
    group(
      "Breaks",
      tool(
        "Insert column break",
        "columnBreak",
        { type: "insertBreak", kind: "column" },
        { inline: true, caption: "Column break" }
      ),
      tool(
        "Next page section break",
        "sectionNext",
        { type: "sectionBreak", kind: "nextPage" },
        { inline: true, caption: "Next page", name: "ribbon.name.nextPageBreak" }
      ),
      tool(
        "Continuous section break",
        "sectionContinuous",
        { type: "sectionBreak", kind: "continuous" },
        { inline: true, caption: "Continuous", name: "ribbon.name.continuousBreak" }
      ),
      tool(
        "Even page section break",
        "sectionEven",
        { type: "sectionBreak", kind: "evenPage" },
        { inline: true, caption: "Even page", name: "ribbon.name.evenPageBreak" }
      ),
      tool(
        "Odd page section break",
        "sectionOdd",
        { type: "sectionBreak", kind: "oddPage" },
        { inline: true, caption: "Odd page", name: "ribbon.name.oddPageBreak" }
      )
    ),
    group(
      "Page background",
      colorSplit(
        "Page color",
        "pageColor",
        [],
        (value, theme) => ({ type: "pageColor", value, ...theme ? { theme } : {} }),
        "#e2efd9",
        { noneLabel: "No Color" }
      ),
      tool(
        "Watermark",
        "watermark",
        { type: "formatDialog", kind: "watermark" },
        { large: true, caption: "Watermark" }
      ),
      tool(
        "Page borders",
        "pageBorders",
        { type: "formatDialog", kind: "pageBorders" },
        { large: true, caption: "Page Borders" }
      )
    ),
    ...buildParagraphSpacing()
  ), panels.get("View").append(
    group(
      "Show",
      tool(
        "Show hidden text",
        "hidden",
        { type: "showHidden" },
        { large: true, caption: "Hidden text", name: "ribbon.name.showHiddenText" }
      ),
      tool("Ruler", "ruler", { type: "ruler" }, { large: true }),
      tool("Gridlines", "gridlines", { type: "gridlines" }, { large: true }),
      tool(
        "Navigation pane",
        "thumbnails",
        { type: "navigation" },
        { large: true, caption: "Navigation", name: "ribbon.name.navigationPane" }
      ),
      tool(
        "Page thumbnails",
        "thumbnails",
        { type: "thumbnails" },
        { large: true, caption: "Thumbnails", name: "ribbon.name.pageThumbnails" }
      )
    ),
    group(
      "Zoom",
      tool(
        "Zoom dialog",
        "zoom",
        { type: "formatDialog", kind: "zoom" },
        { large: true, caption: "Zoom" }
      ),
      menuSelect(
        "Zoom",
        "zoom",
        [
          ["50", "50%"],
          ["75", "75%"],
          ["90", "90%"],
          ["100", "100%"],
          ["125", "125%"],
          ["150", "150%"]
        ],
        (value) => ({ type: "zoom", value: Number(value) })
      ),
      tool(
        "Zoom to 100%",
        "zoom100",
        { type: "zoomFit", mode: "actual" },
        { large: true, caption: "100%" }
      ),
      tool("One page", "onePage", { type: "zoomFit", mode: "page" }, { large: true }),
      tool("Multiple pages", "twoPages", { type: "zoomFit", mode: "pages" }, { large: true }),
      tool("Page width", "pageWidth", { type: "zoomFit", mode: "width" }, { large: true })
    ),
    group(
      "Layout view",
      menuSelect(
        "Layout view",
        "view",
        DOCUMENT_VIEWS.map(([mode, label2]) => [mode, label2]),
        (value) => ({ type: "view", value: isDocumentView(value) ? value : "draft" })
      ),
      tool("Print", "print", { type: "print" }, { large: true })
    ),
    group("Macros", tool("Macros", "view", { type: "macros" }, { large: true }))
  ), panels.get("Layout").querySelector('[data-label="Page setup"]')?.append(launcher("Page setup settings", { type: "formatDialog", kind: "pageSetup" }));
}

// src/docx/header-footer-ribbon.ts
function buildHeaderFooterPanel(panel) {
  panel.append(
    group(
      "Navigation",
      stack(
        tool(
          "Go to Header",
          "header",
          { type: "headerFooterNavigate", target: "header" },
          { inline: true }
        ),
        tool(
          "Go to Footer",
          "footer",
          { type: "headerFooterNavigate", target: "footer" },
          { inline: true }
        )
      ),
      stack(
        tool(
          "Previous Section",
          "previous",
          { type: "headerFooterNavigate", target: "previous" },
          { inline: true }
        ),
        tool(
          "Next Section",
          "next",
          { type: "headerFooterNavigate", target: "next" },
          { inline: true }
        ),
        tool("Link to Previous", "link", { type: "headerFooterLink" }, { inline: true })
      )
    ),
    group(
      "Options",
      stack(
        tool(
          "Different first page",
          "firstPage",
          { type: "page", key: "titlePage", value: "toggle" },
          { inline: true }
        ),
        tool(
          "Different odd and even pages",
          "oddEven",
          { type: "evenOddHeaders" },
          { inline: true }
        )
      )
    ),
    group(
      "Close",
      tool("Close Header and Footer", "close", { type: "headerFooterClose" }, { large: true })
    )
  );
  let position = group(
    "Position",
    stack(
      spinner(
        "Header from Top (inches)",
        (inches2) => ({ type: "headerFooterPosition", kind: "header", inches: inches2 }),
        { min: 0, max: 22, step: 1e-3 }
      ),
      spinner(
        "Footer from Bottom (inches)",
        (inches2) => ({ type: "headerFooterPosition", kind: "footer", inches: inches2 }),
        { min: 0, max: 22, step: 1e-3 }
      )
    )
  );
  panel.insertBefore(position, panel.lastElementChild);
}
function syncHeaderFooterRibbon(toolbar, context, model, editable) {
  let panel = panelOf(toolbar, "header-footer");
  if (panel) {
    let entering = isTabHidden(panel) && !!context;
    setTabHidden(toolbar, "header-footer", "contextual", !context), entering && selectTab(toolbar, "header-footer");
  }
  for (let button of toolbar.querySelectorAll("button[data-action]")) {
    let action2 = JSON.parse(button.dataset.action);
    action2.type === "headerFooterLink" ? (button.disabled = !context || context.index === 0 || !editable, button.setAttribute(
      "aria-pressed",
      String(
        !!context && context.index > 0 && !model.sections?.[context.index]?.[context.kind]?.[context.slot]
      )
    )) : action2.type === "headerFooterClose" ? button.disabled = !context : action2.type === "headerFooterNavigate" && (button.disabled = !context || action2.target === "previous" && context.index === 0 || action2.target === "next" && context.index >= (model.sections?.length ?? 1) - 1);
  }
  let section = context ? model.sections?.[context.index] : void 0;
  for (let [label2, value] of [
    ["Header from Top (inches)", section?.headerDistanceTwips ?? 720],
    ["Footer from Bottom (inches)", section?.footerDistanceTwips ?? 720]
  ]) {
    let input = toolbar.querySelector(`[data-localearialabel="${label2}"]`);
    if (!input) continue;
    input.disabled = !context || !editable, (input.getRootNode() instanceof ShadowRoot ? input.getRootNode().activeElement : document.activeElement) !== input && (input.value = String(+(value / 1440).toFixed(3)));
  }
}

// src/docx/shape-format-ribbon.ts
var WEIGHTS = lineWeights.map((n) => [String(n), `${n} pt`]), PX_PER_INCH = 96;
function buildShapeFormatPanel(panel) {
  panel.append(
    group(
      "Shape Styles",
      colorSplit(
        "Shape fill",
        "shading",
        [],
        (value) => ({ type: "shape", key: "fill", value }),
        "#4472c4",
        { noneLabel: "No Fill" }
      ),
      colorSplit(
        "Shape outline",
        "borders",
        [],
        (value) => ({ type: "shape", key: "outline", value }),
        "#2f528f",
        { noneLabel: "No Outline" }
      ),
      menuSelect(
        "Shape outline weight",
        "lineSpacing",
        WEIGHTS,
        (value) => ({ type: "shape", key: "weight", value: Number(value) }),
        { momentary: true }
      )
    ),
    group(
      "Text",
      tool(
        "Add text",
        "textBox",
        { type: "formatDialog", kind: "shapeText" },
        { large: true, caption: "Add Text" }
      ),
      textDirectionMenu()
    ),
    buildArrangeGroup("shape"),
    group(
      "Size",
      stack(
        spinner("Shape height (inches)", (value) => ({ type: "shape", key: "height", value }), {
          min: 0.05,
          max: 22,
          step: 0.01
        }),
        spinner("Shape width (inches)", (value) => ({ type: "shape", key: "width", value }), {
          min: 0.05,
          max: 22,
          step: 0.01
        })
      )
    )
  );
}
function syncShapeFormat(toolbar, state, editable) {
  let panel = panelOf(toolbar, "shape-format");
  if (!panel) return;
  let shape2 = selectedShape(state), entering = isTabHidden(panel) && !!shape2;
  setTabHidden(toolbar, "shape-format", "contextual", !shape2), entering && selectTab(toolbar, "shape-format");
  let active = shape2 && editable && (shape2.spec.editable || shape2.member);
  for (let control of panel.querySelectorAll("button, select, input"))
    control.disabled = !active && !(control instanceof HTMLButtonElement && control.dataset.action?.includes("shapeText") && shape2);
  if (!shape2) return;
  let set = (label2, value) => {
    let input = panel.querySelector(
      `[data-localearialabel="${label2}"], [aria-label="${label2}"]`
    ), focused = input?.getRootNode() instanceof ShadowRoot ? input.getRootNode().activeElement : document.activeElement;
    input && focused !== input && (input.value = value);
  }, inches2 = (px) => String(+(px / PX_PER_INCH).toFixed(2));
  set("Shape width (inches)", inches2(shape2.member?.box.width ?? shape2.widthPx)), set("Shape height (inches)", inches2(shape2.member?.box.height ?? shape2.heightPx)), set("Wrap text", shapeWrapOf(shape2));
  let points = ((shape2.member ? shape2.member.member.shape?.line ?? shape2.member.member.picture?.outline : shape2.spec.line)?.widthEmu ?? 12700) / 12700;
  set("Shape outline weight", WEIGHTS.some(([v]) => Number(v) === points) ? String(points) : "1");
}
var action = (edit) => ({ type: "picture", key: "format", edit }), menu2 = { inline: true, momentary: true }, levels = [-40, -20, 0, 20, 40], corrections = levels.flatMap(
  (b) => levels.map((c) => ({ brightness: b / 100, contrast: c / 100 }))
), percent = (value) => `${value > 0 ? "+" : ""}${Math.round(value * 100)}%`;
function drawingML(control) {
  return control.dataset.pictureFormat = "", control;
}
function pictureFormatGroups() {
  let correct = menuSelect(
    "Corrections",
    "corrections",
    corrections.map((_, i) => [String(i), ""]),
    (value) => action({ key: "corrections", ...corrections[Number(value)] }),
    menu2
  );
  correct.querySelector("select").dataset.corrections = "";
  let adjust = group(
    "Adjust",
    stack(
      correct,
      menuSelect(
        "Color",
        "shading",
        [
          ["original", "Original Color"],
          ["grayscale", "Grayscale"],
          ["blackWhite", "Black and White"],
          ["sepia", "Sepia"]
        ],
        (value) => action({
          key: "color",
          value
        }),
        menu2
      ),
      menuSelect(
        "Transparency",
        "transparency",
        transparencies.map((n) => [String(n), `${n}%`]),
        (value) => action({ key: "transparency", value: Number(value) / 100 }),
        menu2
      )
    ),
    stack(
      menuSelect(
        "Change Picture",
        "picture",
        [
          ["file", "From a File\u2026"],
          ["clipboard", "From Clipboard"]
        ],
        (value) => ({
          type: "picture",
          key: "changePicture",
          value
        }),
        menu2
      ),
      tool(
        "Compress Pictures",
        "picture",
        { type: "picture", key: "compress" },
        {
          inline: true
        }
      )
    ),
    tool("Reset Picture", "resetPicture", action({ key: "reset" }), { large: true })
  ), styles = group(
    "Picture Styles",
    menuGallery(
      "Picture Styles",
      "picture",
      "pictureStyle",
      PICTURE_STYLES.map((spec) => [spec.key, spec.label]),
      (value) => action({ key: "style", value }),
      { momentary: true }
    ),
    stack(
      colorSplit(
        "Picture Border",
        "borders",
        [],
        (value) => action({ key: "border", value: value === "none" ? "" : value }),
        "#2f528f",
        { noneLabel: "No Outline" }
      ),
      menuSelect(
        "Picture border weight",
        "lineSpacing",
        lineWeights.map((n) => [String(n), `${n} pt`]),
        (value) => action({ key: "weight", value: Number(value) }),
        { ...menu2, caption: "Weight" }
      ),
      menuSelect(
        "Picture Effects",
        "shapes",
        [
          ["none", "No Effects"],
          ["shadow", "Drop Shadow"],
          ["inner", "Inner Shadow"],
          ["glow", "Glow"],
          ["softEdge", "Soft Edges"],
          ["reflection", "Reflection"]
        ],
        (value) => action({
          key: "effect",
          value
        }),
        menu2
      )
    )
  ), label2 = document.createElement("span");
  return label2.textContent = "Picture Border", styles.querySelector("button.ribbon-color").append(label2), [drawingML(adjust), drawingML(styles)];
}
function pictureSizeControls() {
  let size = (key, label2, caption) => {
    let wrapper = spinner(label2, (value) => action({ key, value }), {
      min: 0.01,
      max: 22,
      step: 0.01,
      caption
    });
    return wrapper.querySelector("input").dataset.pictureSize = key, wrapper;
  };
  return drawingML(
    stack(
      size("height", "Picture height (inches)", "Height"),
      size("width", "Picture width (inches)", "Width")
    )
  );
}
function syncPictureControls(panel, node, locale) {
  let legacy = node?.attrs.vmlFloat || node?.attrs.vmlPicture || node?.attrs.signatureLine;
  for (let group3 of panel.querySelectorAll("[data-picture-format]"))
    for (let control of group3.querySelectorAll("button,select,input"))
      if (legacy) {
        let reason = translate(locale, VML_EDIT_REASON);
        control.disabled = true, control.setAttribute("aria-description", reason), control.title = reason;
      } else control.hasAttribute("aria-description") && (control.removeAttribute("aria-description"), control.title = control.getAttribute("aria-label") ?? "");
  if (!node) return;
  for (let input of panel.querySelectorAll("input[data-picture-size]")) {
    if (input.matches(":focus")) continue;
    let px = Number(node.attrs[input.dataset.pictureSize === "height" ? "heightPx" : "widthPx"]);
    input.value = String(+(px / 96).toFixed(2));
  }
  let select = panel.querySelector("[data-corrections]");
  if (select && select.dataset.corrections !== locale) {
    select.dataset.corrections = locale;
    let b = translate(locale, "Brightness"), c = translate(locale, "Contrast");
    corrections.forEach(({ brightness, contrast }, index) => {
      select.options[index].textContent = `${b} ${percent(brightness)}, ${c} ${percent(contrast)}`;
    });
  }
}

// src/docx/picture-format-ribbon.ts
var ASPECT_RATIOS = Object.keys(aspectRatioLabels);
function buildPictureFormatPanel(panel) {
  let graphicsFill = tool(
    "Graphics Fill",
    "formatPicture",
    { type: "picture", key: "graphicsFill" },
    { large: true }
  );
  graphicsFill.dataset.graphicsFill = "";
  let crop = tool("Crop", "crop", { type: "picture", key: "crop" }, { large: true });
  crop.dataset.pictureCrop = "";
  let cropToShape = tool(
    "Crop to Shape",
    "cropShape",
    { type: "picture", key: "cropToShape" },
    { inline: true }
  );
  cropToShape.dataset.pictureCrop = "shape";
  let aspect = menuSelect(
    "Aspect Ratio",
    "aspectRatio",
    ASPECT_RATIOS.map((ratio) => [ratio, ratio]),
    (value) => ({ type: "picture", key: "aspectRatio", value }),
    { inline: true, momentary: true }
  );
  aspect.querySelector("select").dataset.pictureCrop = "", panel.append(
    ...pictureFormatGroups(),
    group("Graphics Styles", graphicsFill),
    buildArrangeGroup("picture"),
    group(
      "Size",
      crop,
      stack(
        cropToShape,
        aspect,
        tool(
          "Format picture",
          "formatPicture",
          { type: "formatPicture" },
          { inline: true, caption: "Format", name: "ribbon.name.formatPicture" }
        )
      ),
      pictureSizeControls()
    )
  );
}
function syncPictureFormat(toolbar, state, editable, locale = "en") {
  let panel = panelOf(toolbar, "picture-format");
  if (!panel) return;
  let pos = selectedPicturePos(state), entering = isTabHidden(panel) && pos !== void 0;
  setTabHidden(toolbar, "picture-format", "contextual", pos === void 0), entering && selectTab(toolbar, "picture-format");
  for (let control of panel.querySelectorAll("button, select, input"))
    control.disabled = !editable || pos === void 0;
  let node = pos === void 0 ? null : state.doc.nodeAt(pos);
  syncPictureControls(panel, node, locale);
  for (let crop of panel.querySelectorAll(
    "[data-picture-crop]"
  ))
    if (node?.attrs.vmlPicture ? crop.dataset.pictureCrop === "shape" : node?.attrs.vmlFloat) {
      let reason = translate(locale, node?.attrs.vmlPicture ? VML_EDIT_REASON : VML_CROP_REASON);
      crop.disabled = true, crop.title = reason, crop.setAttribute("aria-description", reason);
    } else
      crop.title = crop.getAttribute("aria-label") ?? "", crop.removeAttribute("aria-description");
  let wrap = panel.querySelector(
    '[data-localearialabel="Wrap text"], [aria-label="Wrap text"]'
  );
  node && wrap && (wrap.value = pictureWrapOf(node));
  let graphics = panel.querySelector("[data-graphics-fill]");
  graphics && (graphics.hidden = !node?.attrs.svgPartName, graphics.parentElement && (graphics.parentElement.hidden = graphics.hidden), graphics.disabled = !editable || !node?.attrs.svgPartName);
}
var ADD_SHAPE = DIAGRAM_ADD_SHAPE_COMMANDS.map((c) => [c.key, c.label]), label = (key) => DIAGRAM_DESIGN_COMMANDS.find((command) => command.key === key)?.label ?? key;
function smartArtFormatGallery(kind) {
  defineGallery();
  let gallery = document.createElement("office-ui-gallery");
  return gallery.dataset.smartartFormat = kind, gallery.addEventListener("office-gallery-pick", (event) => {
    let { itemId } = event.detail, kit = loadedSmartArtKit();
    kit ? kit.pickSmartArtFormat(gallery, kind, itemId) : loadSmartArtKit().then((loaded) => loaded.pickSmartArtFormat(gallery, kind, itemId));
  }), gallery;
}
function buildSmartArtDesignPanel(panel) {
  panel.append(
    group(
      DIAGRAM_DESIGN_GROUPS.create,
      menuSelect(
        DIAGRAM_ADD_SHAPE_LABEL,
        "addShape",
        ADD_SHAPE,
        (value) => ({ type: "smartArt", key: value }),
        { momentary: true }
      ),
      tool(
        label("textPane"),
        "textPane",
        { type: "smartArt", key: "textPane" },
        { large: true, className: "dve-smartart-text-pane-toggle" }
      ),
      stack(
        tool(label("promote"), "promote", { type: "smartArt", key: "promote" }, { inline: true }),
        tool(label("demote"), "demote", { type: "smartArt", key: "demote" }, { inline: true })
      ),
      stack(
        tool(label("moveUp"), "moveUp", { type: "smartArt", key: "moveUp" }, { inline: true }),
        tool(
          label("moveDown"),
          "moveDown",
          { type: "smartArt", key: "moveDown" },
          { inline: true }
        )
      )
    ),
    group(
      DIAGRAM_DESIGN_GROUPS.layouts,
      tool(
        label("changeLayout"),
        "changeLayout",
        { type: "smartArt", key: "changeLayout" },
        { large: true }
      )
    ),
    group("SmartArt Styles", smartArtFormatGallery("style"), smartArtFormatGallery("colors"))
  );
}
var shown = /* @__PURE__ */ new WeakMap();
function fillGalleries(toolbar, node, editable) {
  let kit = loadedSmartArtKit();
  if (!kit) return false;
  let diagram = node && parseDiagram(node.attrs.diagram);
  return kit.syncSmartArtFormatGalleries(
    toolbar,
    !diagram || !editable,
    diagram?.colorsId,
    diagram?.quickStyleId
  ), true;
}
function syncSmartArtDesign(toolbar, state, editable, textPaneOpen) {
  let node = selectedDiagramNode(state), locale = toolbar.dataset.editorLocale, filled = !!(node && loadedSmartArtKit()), last = shown.get(toolbar);
  if (last && last.node === node && last.editable === editable && last.textPaneOpen === textPaneOpen && last.locale === locale && last.filled === filled)
    return;
  let panel = panelOf(toolbar, "smartart-design");
  if (!panel) return;
  let now = { node, editable, textPaneOpen, locale, filled };
  shown.set(toolbar, now);
  let selected = !!(node && parseDiagram(node.attrs.diagram));
  node && !filled ? loadSmartArtKit().then(
    () => {
      shown.get(toolbar) === now && (now.filled = fillGalleries(toolbar, node, now.editable));
    },
    () => {
    }
  ) : (last?.node || filled) && fillGalleries(toolbar, node, editable);
  let entering = isTabHidden(panel) && selected;
  setTabHidden(toolbar, "smartart-design", "contextual", !selected), entering && selectTab(toolbar, "smartart-design");
  for (let control of panel.querySelectorAll(
    "button, select"
  ))
    control.disabled = !selected || !editable;
  panel.querySelector(".dve-smartart-text-pane-toggle")?.setAttribute("aria-pressed", String(textPaneOpen));
}
function localizeSmartArtGalleries(root) {
  loadedSmartArtKit()?.syncSmartArtFormatGalleries(root);
}
var LEGEND = [
  ["none", "None"],
  ["r", "Right"],
  ["t", "Top"],
  ["l", "Left"],
  ["b", "Bottom"]
], ELEMENTS = [
  ["title", "Chart Title"],
  ["legend", "Legend"],
  ["dataLabels", "Data Labels"]
];
function chartDesignGallery(kind) {
  defineGallery();
  let gallery = document.createElement("office-ui-gallery");
  return gallery.dataset.chartGallery = kind, gallery.addEventListener("office-gallery-pick", (event) => {
    let { itemId } = event.detail;
    emit(gallery, "ribbon-action", { type: "chart", key: "design", gallery: kind, item: itemId });
  }), gallery;
}
var galleries, loadingGalleries;
function buildChartDesignPanel(panel) {
  panel.append(
    group(
      "Chart Layouts",
      menuSelect(
        "Add Chart Element",
        "chartType",
        ELEMENTS,
        (value) => ({ type: "chart", key: "addElement", value }),
        { momentary: true }
      ),
      chartDesignGallery("layouts"),
      menuSelect("Legend", "legend", LEGEND, (value) => ({ type: "chart", key: "legend", value }), {
        momentary: true
      })
    ),
    group("Chart Styles", chartDesignGallery("colors"), chartDesignGallery("styles")),
    group(
      "Data",
      tool(
        "Switch Row/Column",
        "chartType",
        { type: "chart", key: "switchRowColumn" },
        { large: true, caption: "Switch Row/Column" }
      ),
      tool(
        "Select Data",
        "editData",
        { type: "formatDialog", kind: "chartData" },
        { large: true, caption: "Select Data" }
      ),
      tool(
        "Edit Data",
        "editData",
        { type: "formatDialog", kind: "chartData" },
        { large: true, caption: "Edit Data" }
      )
    ),
    group(
      "Type",
      tool(
        "Change Chart Type",
        "chartType",
        { type: "formatDialog", kind: "changeChartType" },
        { large: true, caption: "Change Chart Type" }
      )
    ),
    group(
      "Current Selection",
      tool(
        "Format Selection",
        "formatSelection",
        { type: "chart", key: "format" },
        { large: true, caption: "Format Selection" }
      )
    )
  );
}
function syncChartDesign(toolbar, state, editable, theme) {
  let panel = panelOf(toolbar, "chart-design");
  if (!panel) return;
  let chart = selectedChart(state), entering = isTabHidden(panel) && !!chart;
  setTabHidden(toolbar, "chart-design", "contextual", !chart), entering && selectTab(toolbar, "chart-design");
  let active = !!(chart?.editable && editable);
  for (let control of panel.querySelectorAll(
    "button, select"
  ))
    control.closest("office-ui-gallery") || (control.disabled = !active);
  if (galleries ? galleries.syncChartDesignGalleries(panel, chart?.chart, active, theme) : chart && (loadingGalleries ??= import('./chart-design-galleries-SY7QELXE.js')).then((loaded) => {
    galleries = loaded;
    let current = selectedChart(state);
    loaded.syncChartDesignGalleries(panel, current?.chart, active, theme);
  }), !chart) return;
  let legend = panel.querySelector(
    '[data-localearialabel="Legend"], [aria-label="Legend"]'
  );
  legend && (legend.value = chart.chart.chartSpace?.legend?.position ?? chart.chart.chartExSpace?.legend?.position ?? "none");
}

// src/docx/ribbon.ts
function createRibbon(locale = "en") {
  defineRibbon();
  let root = document.createElement("office-ui-ribbon");
  root.className = "dve-ribbon", root.setAttribute("role", "toolbar"), root.setAttribute("aria-label", "Document formatting"), root.setAttribute("label", "Ribbon tabs"), root.setAttribute("file-label", "File"), root.setAttribute("file-expanded", "false"), root.setAttribute("collapse-label", "Collapse the ribbon");
  let panels = /* @__PURE__ */ new Map();
  for (let name of [
    "Home",
    "Insert",
    "Draw",
    "Design",
    "Layout",
    "References",
    "Mailings",
    "Review",
    "View",
    "Help",
    "Table Design",
    "Table Layout",
    "Header & Footer",
    "Shape Format",
    "Picture Format",
    "SmartArt Design",
    "Chart Design",
    "Equation",
    "Outlining"
  ]) {
    let key = name === "Header & Footer" ? "header-footer" : name.toLowerCase().replace(/ /g, "-"), panel = document.createElement("div");
    panel.className = "ribbon-panel", panel.dataset.ribbonTab = key, panel.dataset.label = name, panel.dataset.panel = name, panel.id = `dve-panel-${key}`, panel.tabIndex = 0, [
      "Table Design",
      "Table Layout",
      "Header & Footer",
      "Shape Format",
      "Picture Format",
      "Chart Design",
      "Outlining",
      "SmartArt Design",
      "Equation"
    ].includes(name) && (panel.dataset.contextual = ""), panels.set(name, panel);
  }
  buildHomePanel(panels), buildOtherPanels(panels), buildNativeTabs(panels), panels.get("Layout").append(buildArrangeGroup(), group("Text", textDirectionMenu())), buildMailings(panels.get("Mailings")), buildHeaderFooterPanel(panels.get("Header & Footer")), buildShapeFormatPanel(panels.get("Shape Format")), buildPictureFormatPanel(panels.get("Picture Format")), buildSmartArtDesignPanel(panels.get("SmartArt Design")), buildChartDesignPanel(panels.get("Chart Design")), buildEquationPanel(panels.get("Equation"));
  for (let panel of panels.values()) root.append(panel);
  for (let key of [
    "outlining",
    ...TABLE_TABS,
    "header-footer",
    "shape-format",
    "picture-format",
    "chart-design",
    "smartart-design",
    "equation"
  ])
    setTabHidden(root, key, "contextual", true);
  setComboValue(root.querySelector('[aria-label="Font family"]'), "Calibri"), setComboValue(root.querySelector('[aria-label="Font size"]'), "11"), root.querySelector('[aria-label="Zoom"]').value = "100", root.querySelector('[aria-label="Layout view"]').value = "draft", attachRibbonBehavior(root), attachRibbonOverflow(root), root.addEventListener("office-ribbon-select", (event) => {
    event instanceof CustomEvent && event.detail?.tab === "design" && preloadDesignGallery();
  }), root.addEventListener("click", (event) => {
    let target = event.target.closest("button[data-action]");
    target && emit(target, "ribbon-action", JSON.parse(target.dataset.action));
  });
  for (let type of ["pointerover", "focusin", "change"])
    root.addEventListener(type, (event) => {
      event.target instanceof HTMLSelectElement && syncSelectTitles(event.target.parentElement);
    });
  return setRibbonLocale(root, locale), mountInsertPartsRibbon(root), root;
}
function syncSelectTitles(root) {
  for (let select of root.querySelectorAll("select")) {
    let text = select.selectedOptions[0]?.textContent?.trim() ?? "";
    text && select.title !== text && (select.title = text);
  }
}
function syncButtonTitles(root) {
  for (let button of root.querySelectorAll("button")) {
    if (button.hasAttribute("data-unavailable")) continue;
    let id = button.dataset.localearialabel, label2 = button.dataset.localename && id ? translate(localeOf(button), id) : button.getAttribute("aria-label");
    if (!label2) continue;
    let hint = shortcutHint(id ?? label2), title = hint ? `${label2} (${hint})` : label2;
    (button.textContent?.trim() || hint) && button.title !== title && (button.title = title);
  }
}
function mountInsertPartsRibbon(root) {
  return import('./insert-parts-ribbon-7GQALUCS.js').then((module) => module.mountInsertParts(root));
}
function setRibbonLocale(root, value) {
  let locale = normalizeEditorLocale(value);
  root.dataset.editorLocale = locale, localizeElement(root, locale), localizeSmartArtGalleries(root);
  for (let panel of panelsOf(root))
    "addIn" in panel.dataset || (panel.dataset.label = translate(locale, `tab.${panel.dataset.ribbonTab}`));
  root.setAttribute("file-label", translate(locale, "File")), root.setAttribute("overflow-label", ""), root.setAttribute("collapse-label", translate(locale, "Collapse the ribbon")), syncSelectTitles(root), syncButtonTitles(root), refitRibbon(root);
}
async function loadTablePanels(root) {
  let [{ buildTablePanels, syncTableControls }] = await Promise.all([
    import('./table-ribbon-E2SBA6QL.js'),
    loadTableLocalization()
  ]), design = panelOf(root, "table-design"), layout = panelOf(root, "table-layout");
  return design && layout && (buildTablePanels(design, layout), setRibbonLocale(root, localeOf(root)), reapplyRibbonVisibility(root)), syncTableControls;
}

// src/docx/table-tab-context.ts
function tableTabContext(state) {
  let { $from } = state.selection, $to = state.selection.ranges.at(-1)?.$to ?? state.selection.$to;
  for (let depth = $from.depth - 2; depth >= 1; depth--) {
    let node = $from.node(depth);
    if (node.type.name === "table")
      return $to.depth < depth + 2 || $to.node(depth) !== node ? void 0 : {
        node,
        pos: $from.before(depth),
        top: $from.index(depth),
        bottom: $to.index(depth),
        firstColumn: $from.index(depth + 1),
        lastColumn: $to.index(depth + 1),
        plain: node.attrs.structureEditable !== false
      };
  }
}
function canRepeatAt(context) {
  for (let row2 = 0; row2 < context.top; row2++)
    if (!context.node.child(row2).attrs.properties?.header) return false;
  return true;
}
function tableTabReason(core, key, context) {
  if (!context) return "tableTab.selectCell";
  if (key === "gridlines") return;
  let gridAware = key === "distributeRows" || key === "distributeColumns";
  if (!context.plain && !(gridAware && context.node.attrs.restructurable))
    return "tableTab.rectangular";
  if (key !== "select") {
    if (key !== "formula" && key !== "pen" && core.recordsChanges()) return "tableTab.tracking";
    if (!bodyEditable(core)) return "tableTab.editable";
    if (key === "repeat" && !canRepeatAt(context)) return "tableTab.headerStart";
    if (key === "formula" && (context.top !== context.bottom || context.firstColumn !== context.lastColumn))
      return "tableTab.selectCell";
  }
}
var bodyEditable = (core) => !!(core.view?.editable && core.canEditBody() && core.targetView() === core.view && !core.collab.active && !core.model.protection?.enforced);
function freeformTableReason(core) {
  if (core.recordsChanges()) return "tableTab.tracking";
  if (!bodyEditable(core)) return "tableTab.editable";
}
var panelSync = /* @__PURE__ */ new WeakMap();
function syncTableTab(core, measure = false) {
  let { toolbar } = core.shell, view = core.targetView();
  if (!toolbar || !view) return;
  let context = tableTabContext(view.state), sync = panelSync.get(toolbar);
  if (sync) {
    sync(core, toolbar, view, context, measure);
    return;
  }
  !context || toolbar.dataset.tablePanels || (toolbar.dataset.tablePanels = "loading", loadTablePanels(toolbar).then((sync2) => {
    toolbar.dataset.tablePanels = "ready", panelSync.set(toolbar, sync2), core.shell.toolbar === toolbar && syncTableTab(core);
  }).catch((error) => {
    delete toolbar.dataset.tablePanels, core.host.reportError(error);
  }));
}
function tableCells(node, tablePos) {
  let cells = [];
  return node.forEach(
    (row2, rowOffset, rowIndex) => row2.forEach(
      (cell, offset, column) => cells.push({ row: rowIndex, column, node: cell, pos: tablePos + rowOffset + offset + 2 })
    )
  ), cells;
}

export { DEFAULT_REVIEW_MARKUP, EDITOR_BINDING_LABELS, FIELD_BINDING_LABELS, INSERT_COLUMN_BREAK_BINDING, INSERT_LINK_BINDING, TABLE_LOOK_OPTIONS, TABLE_TABS, applyMultilingualAction, balloonElement, canRepeatAt, cellBalloon, createRibbon, createShortcutRegistry, formatDateTime, formatKeys, freeformTableReason, insertLinkShortcutKeys, insertPlainText, installKeyboard, isMacPlatform, paragraphBalloons, reviewersOf, setRibbonLocale, shownChanges, syncArrange, syncChartDesign, syncHeaderFooterRibbon, syncMultilingualControls, syncPictureFormat, syncSelectTitles, syncShapeFormat, syncShowMarkupMenu, syncSmartArtDesign, syncTableTab, tableBalloon, tableCells, tableTabContext, tableTabReason, textDirectionMenu, toggleReviewMarkup };
