import { tool, menuSelect, group, stack } from './chunk-MYBHPSZO.js';
import { ribbonIcon } from './chunk-AIVGOBMC.js';
import { PluginKey, Plugin, NodeSelection } from 'prosemirror-state';

var STRUCTURE_BUTTONS = [
  ["fraction", "Fraction", "fraction"],
  ["script", "Script", "script"],
  ["radical", "Radical", "radical"],
  ["integral", "Integral", "integral"],
  ["largeOperator", "Large Operator", "equation"],
  ["bracket", "Bracket", "bracket"],
  ["function", "Function", "mathFunction"],
  ["accent", "Accent", "accent"],
  ["limitLog", "Limit and Log", "limitLog"],
  ["operator", "Operator", "mathOperator"],
  ["matrix", "Matrix", "matrix"]
], gallery = (value) => ({ type: "equation", key: "gallery", value });
function opensGallery(button, value) {
  return button.dataset.equationGallery = value, button.setAttribute("aria-haspopup", "menu"), button.setAttribute("aria-expanded", "false"), button;
}
function equationSplit() {
  let wrap = document.createElement("div");
  wrap.className = "ribbon-split-inline ribbon-command-split ribbon-command-split-large";
  let main = tool("Equation", "equation", { type: "equation", key: "new" }, { large: true }), caret = tool("Built-In Equations", "caret", gallery("insert-builtIn"), {
    className: "ribbon-menu ribbon-menu-caret dve-equation-caret"
  });
  return caret.replaceChildren(ribbonIcon("caret", 12)), wrap.append(main, opensGallery(caret, "insert-builtIn")), wrap;
}
function buildEquationPanel(panel) {
  let ink = tool(
    "Ink Equation",
    "inkEquation",
    { type: "equation", key: "ink" },
    { large: true }
  );
  ink.dataset.equationInk = "", ink.dataset.unavailable = "", ink.disabled = true, ink.title = "Ink Equation needs handwriting recognition, which this editor does not have.";
  let builtIn = opensGallery(
    tool("Equation", "equation", gallery("builtIn"), { large: true }),
    "builtIn"
  );
  builtIn.dataset.equationAny = "";
  let symbols = opensGallery(
    tool("Symbols", "symbol", gallery("symbols"), { large: true }),
    "symbols"
  ), convert = menuSelect(
    "Convert",
    "changeCase",
    [
      ["currentProfessional", "Current - Professional"],
      ["currentLinear", "Current - Linear"],
      ["allProfessional", "All - Professional"],
      ["allLinear", "All - Linear"]
    ],
    (value) => ({ type: "equation", key: "convert", value }),
    { momentary: true, inline: true }
  );
  convert.dataset.equationAny = "", panel.classList.add("dve-equation-panel");
  let format = (value, label) => {
    let button = tool(
      label,
      value === "unicode" ? "symbol" : "equation",
      { type: "equation", key: "format", value },
      { inline: true, className: "dve-equation-format" }
    );
    return button.dataset.equationFormat = value, button.setAttribute("aria-pressed", String(value === "unicode")), button;
  };
  panel.append(
    group(
      "Tools",
      builtIn,
      ink,
      stack(
        convert,
        tool(
          "Normal Text",
          "normalText",
          { type: "equation", key: "normalText" },
          { inline: true, className: "dve-equation-normal-text" }
        )
      ),
      stack(format("unicode", "Unicode"), format("latex", "LaTeX"))
    ),
    group("Symbols", symbols),
    group(
      "Structures",
      ...STRUCTURE_BUTTONS.map(
        ([value, label, icon]) => opensGallery(tool(label, icon, gallery(value), { large: true }), value)
      )
    )
  );
}
function selectedEquationPos(state) {
  let { selection } = state;
  return selection instanceof NodeSelection && selection.node.type.name === "equation" ? selection.from : void 0;
}
var trackKey = new PluginKey("equationTrack"), equationTrackPlugin = () => new Plugin({
  key: trackKey,
  state: {
    init: (_config, state) => ({ pos: selectedEquationPos(state), same: false }),
    apply(tr, value, _old, state) {
      let pos = selectedEquationPos(state), mapped = value.pos === void 0 ? void 0 : tr.mapping.map(value.pos);
      return { pos, same: pos !== void 0 && pos === mapped };
    }
  }
});
function sameEquation(state) {
  return trackKey.getState(state)?.same ?? false;
}

export { buildEquationPanel, equationSplit, equationTrackPlugin, sameEquation, selectedEquationPos };
