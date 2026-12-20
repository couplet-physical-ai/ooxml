import { freeformTableReason, tableTabReason, TABLE_LOOK_OPTIONS, canRepeatAt, textDirectionMenu } from './chunk-MEMDL3FU.js';
import './chunk-XHJJUU4V.js';
import './chunk-JSYSA4ZH.js';
import './chunk-3LT6TJYK.js';
import './chunk-ZZUX2FBI.js';
import './chunk-WOFLDOT6.js';
import './chunk-SQRRQOZ2.js';
import './chunk-2AZB2GWX.js';
import './chunk-ANRZNAGD.js';
import './chunk-CBKCDKX5.js';
import './chunk-IGOO5A6Z.js';
import './chunk-LACM3QU7.js';
import './chunk-OWNZK2S2.js';
import './chunk-SSC5GBMW.js';
import './chunk-XKXWONYI.js';
import './chunk-RGEZWTHL.js';
import './chunk-QGWYIPRI.js';
import './chunk-6IHET2RT.js';
import './chunk-QXQX7BJN.js';
import './chunk-YWXTCBDD.js';
import './chunk-PRM37JPW.js';
import { tool, group, stack, row, menuSelect, spinner } from './chunk-MYBHPSZO.js';
import './chunk-BIMWSURU.js';
import './chunk-YT74G3VA.js';
import './chunk-AIVGOBMC.js';
import './chunk-KGFONXPF.js';
import { translate } from './chunk-Z7YCQDRB.js';
import './chunk-H5AT22L4.js';
import './chunk-XDXV6CB6.js';
import './chunk-4KOXU7WR.js';
import './chunk-T6EMGSYR.js';
import './chunk-IQYJ42MR.js';
import './chunk-H3QEETLK.js';
import './chunk-TZ2VVY2T.js';
import './chunk-SYGHA7SR.js';
import './chunk-2TCULM42.js';
import './chunk-CKDVQ2AH.js';
import './chunk-U4YVPWTS.js';
import './chunk-TETCYCAV.js';
import './chunk-3XKF7JBA.js';
import './chunk-MZGVOHL4.js';
import './chunk-QHBIZZ3I.js';
import './chunk-7X42NJZ3.js';
import './chunk-4INH5I6K.js';
import './chunk-XGNGEFUC.js';
import './chunk-DHWAV7LQ.js';
import './chunk-MWREP5AP.js';
import './chunk-HN33O5PV.js';
import './chunk-TTNA77S6.js';
import './chunk-WC5W64BE.js';
import './chunk-CTSB7KYE.js';
import './chunk-MAEH2HZS.js';
import './chunk-UBTDBINW.js';
import './chunk-CNLG6MPB.js';
import './chunk-LC3J4FK3.js';
import './chunk-5M7LW5LN.js';
import './chunk-BLDJNF5J.js';
import './chunk-442Y4HNT.js';
import './chunk-RC3W3CDI.js';
import './chunk-O2P4IQXC.js';
import { DEFAULT_TABLE_LOOK, forcesTrackChanges } from 'ooxml-core/docx/ui';

function selectedCellSize(core, view, context, height) {
  let row2 = context.node.maybeChild(context.top), cell = row2?.maybeChild(context.firstColumn), explicit = height ? row2?.attrs.properties?.heightTwips : cell?.attrs.widthTwips;
  if (typeof explicit == "number" && explicit > 0) return explicit / 1440;
  let table = view.nodeDOM(context.pos), draftRow = table instanceof HTMLTableElement ? table.rows[context.top] : void 0, paragraph = cell?.firstChild?.attrs.id, printed = core.pages.viewMode === "print" && typeof paragraph == "string" ? core.shell.canvas?.querySelector(
    `[data-table-cell-paragraph="${CSS.escape(paragraph)}"]`
  ) : void 0, measured = height ? printed?.offsetHeight || draftRow?.offsetHeight : printed?.offsetWidth || draftRow?.cells[context.firstColumn]?.offsetWidth;
  return measured ? measured / 96 : void 0;
}
function lookOf(core, context) {
  return context?.node.attrs.tableLook ?? (context && !context.node.attrs.tablePropertiesKnown ? core.model.blocks.find(
    (block) => block.type === "table" && block.id === context.node.attrs.id
  )?.look : void 0) ?? DEFAULT_TABLE_LOOK;
}
function repeatedState(context) {
  if (!context) return "false";
  let first = !!context.node.child(context.top).attrs.properties?.header;
  for (let row2 = context.top + 1; row2 <= context.bottom; row2++)
    if (!!context.node.child(row2).attrs.properties?.header !== first) return "mixed";
  return first ? "true" : "false";
}
var lastTableSync = /* @__PURE__ */ new WeakMap();
function tableControlSignature(core, view, context, look, repeat) {
  let row2 = context?.node.maybeChild(context.top), cell = context && row2?.maybeChild(context.firstColumn);
  return JSON.stringify([
    core.locale,
    core.shell.toolbar?.dataset.tablePanels,
    view.editable,
    core.view?.editable,
    view === core.view,
    core.canEditBody(),
    core.collab.active,
    core.model.protection?.enforced,
    core.recordsChanges(),
    forcesTrackChanges(core.model.protection),
    core.shell.canvas?.hasAttribute("data-table-gridlines"),
    core.shell.canvas?.dataset.tableDraw,
    core.pages.viewMode,
    context && [
      context.node.attrs.id,
      context.pos,
      context.plain,
      context.top,
      context.bottom,
      context.firstColumn,
      context.lastColumn,
      view.state.selection.ranges.length,
      look,
      canRepeatAt(context),
      repeat,
      row2?.attrs.properties,
      context.node.attrs.grid,
      context.node.attrs.tableLayout,
      context.node.attrs.widthPercent,
      context.node.attrs.widthTwips,
      cell?.attrs.widthTwips,
      cell?.attrs.widthPercent
    ]
  ]);
}
function syncTableControls(core, toolbar, view, context, measure) {
  let { canvas } = core.shell, look = lookOf(core, context), repeat = repeatedState(context), signature = tableControlSignature(core, view, context, look, repeat), previous = lastTableSync.get(toolbar);
  if (!(!measure && previous?.view === view && previous.signature === signature)) {
    lastTableSync.set(toolbar, { view, signature });
    for (let control of toolbar.querySelectorAll("[data-table-command]")) {
      let key = control.dataset.tableCommand, reason = control.dataset.drawMode === "draw" || control.dataset.drawMode === "erase" ? freeformTableReason(core) : tableTabReason(core, key, context);
      if (control.disabled = !!reason, reason ? (control.title = translate(core.locale, reason), control.setAttribute("aria-description", control.title)) : (control.title = control.getAttribute("aria-label") ?? "", control.removeAttribute("aria-description")), key === "look") {
        let option = TABLE_LOOK_OPTIONS.find(([flag]) => flag === control.dataset.lookFlag);
        if (option) {
          let [flag, , inverse] = option;
          control.setAttribute("aria-pressed", String(!!look[flag] !== inverse));
        }
      } else if (key === "repeat")
        control.setAttribute("aria-pressed", repeat);
      else if (key === "gridlines")
        control.setAttribute(
          "aria-pressed",
          String(!!canvas?.hasAttribute("data-table-gridlines"))
        );
      else if (key === "draw")
        control.setAttribute(
          "aria-pressed",
          String(canvas?.dataset.tableDraw === control.dataset.drawMode)
        );
      else if (key === "size" && control instanceof HTMLInputElement && !control.matches(":focus")) {
        let value = context && selectedCellSize(core, view, context, control.dataset.dimension === "height");
        control.value = value === void 0 ? "" : String(Number(value.toFixed(2)));
      }
    }
  }
}

// src/docx/table-ribbon.ts
var draw = (label, value, icon, large = false) => {
  let control = tool(label, icon, { type: "tableTab", key: "draw", value }, large ? { large: true } : { inline: true });
  return control.dataset.tableCommand = "draw", control.dataset.drawMode = value, control.setAttribute("aria-pressed", "false"), control;
}, command = (label, icon, key, options = {}) => {
  let look = options.large ? { large: true, ...options.caption ? { caption: options.caption } : {} } : options.iconOnly ? {} : { inline: true }, button = tool(label, icon, { type: "tableTab", key }, look);
  return button.dataset.tableCommand = key, key === "styles" && button.setAttribute("aria-haspopup", "listbox"), button;
};
function menu(label, icon, choices, getAction, key, inline = false, caption) {
  let control = menuSelect(
    label,
    icon,
    choices.map(([value, text]) => [value, text]),
    (value) => {
      let option = choices.find(([id]) => id === value);
      return getAction(option?.[0] ?? choices[0][0]);
    },
    { momentary: true, compact: false, ...caption ? { caption } : {} }
  );
  return inline && control.classList.add("dve-table-inline-menu"), control.querySelector("select").dataset.tableCommand = key, control;
}
var STYLES = [
  ["single", "Single line"],
  ["double", "Double line"],
  ["dotted", "Dotted line"],
  ["dashed", "Dashed line"]
], WEIGHTS = [
  ["4", "0.5 pt"],
  ["6", "0.75 pt"],
  ["8", "1 pt"],
  ["12", "1.5 pt"],
  ["18", "2.25 pt"]
], BORDERS = [
  ["all", "All borders"],
  ["none", "No border"],
  ["outside", "Outside borders"],
  ["top", "Top border"],
  ["bottom", "Bottom border"],
  ["left", "Left border"],
  ["right", "Right border"],
  ["insideH", "Inside horizontal border"],
  ["insideV", "Inside vertical border"]
];
function design(panel) {
  let options = TABLE_LOOK_OPTIONS.map(([flag, label]) => {
    let control = tool(label, "table", { type: "tableTab", key: "look", flag }, { inline: true });
    return control.dataset.tableCommand = "look", control.dataset.lookFlag = flag, control.setAttribute("aria-pressed", "false"), control;
  });
  panel.append(
    group("Table Style Options", stack(...options.slice(0, 3)), stack(...options.slice(3))),
    group(
      "Table Styles",
      command("Table Styles", "table", "styles"),
      command("Table Shading", "shading", "shading")
    ),
    group(
      "Draw Borders",
      stack(
        menu(
          "Border Styles",
          "borders",
          [
            ["grid", "Thin solid"],
            ["accent", "Accent double"]
          ],
          (value) => ({ type: "tableTab", key: "pen", property: "style", value }),
          "pen",
          true
        ),
        menu(
          "Line Style",
          "borders",
          STYLES,
          (value) => ({ type: "tableTab", key: "pen", property: "style", value }),
          "pen",
          true
        ),
        menu(
          "Line Weight",
          "borders",
          WEIGHTS,
          (value) => ({ type: "tableTab", key: "pen", property: "sizeEighthPoints", value }),
          "pen",
          true
        )
      ),
      stack(
        menu(
          "Pen Color",
          "fontColor",
          [
            ["auto", "Automatic"],
            ["#4472C4", "Blue"],
            ["#C00000", "Red"],
            ["#008000", "Green"]
          ],
          (value) => ({ type: "tableTab", key: "pen", property: "color", value }),
          "pen",
          true
        ),
        menu(
          "Table Borders",
          "borders",
          BORDERS,
          (value) => ({ type: "tableTab", key: "borders", value }),
          "borders",
          true
        )
      ),
      draw("Border Painter", "paint", "formatPainter")
    )
  );
}
var ALIGNMENTS = {
  top: { left: "Align Top Left", center: "Align Top Center", right: "Align Top Right" },
  center: { left: "Align Center Left", center: "Align Center", right: "Align Center Right" },
  bottom: { left: "Align Bottom Left", center: "Align Bottom Center", right: "Align Bottom Right" }
};
function layout(panel) {
  let size = (dimension, label, caption) => {
    let control = spinner(
      label,
      (value) => ({ type: "tableTab", key: "size", dimension, value }),
      { min: 0.01, max: 22, step: 0.01, caption }
    ), input = control.querySelector("input");
    return input.dataset.tableCommand = "size", input.dataset.dimension = dimension, control;
  }, gridlines = command("View Gridlines", "gridlines", "gridlines");
  gridlines.setAttribute("aria-pressed", "false"), panel.prepend(
    // Word's Table group stacks Select, View Gridlines and Properties, captioned Select.
    group(
      "Table",
      stack(
        menu(
          "Select Table Parts",
          "table",
          [
            ["cell", "Select Cell"],
            ["column", "Select Column"],
            ["row", "Select Row"],
            ["table", "Select Table"]
          ],
          (value) => ({ type: "tableTab", key: "select", value }),
          "select",
          true,
          "Select"
        ),
        gridlines,
        tool(
          "Table properties",
          "table",
          { type: "formatDialog", kind: "tableProperties" },
          { inline: true, caption: "Properties", name: "ribbon.name.tableProperties" }
        )
      )
    ),
    group(
      "Draw",
      draw("Draw Table", "draw", "drawTable", true),
      draw("Eraser", "erase", "tableEraser", true)
    )
  ), panel.append(
    group(
      "Cell Size",
      menu(
        "AutoFit",
        "table",
        [
          ["contents", "AutoFit Contents"],
          ["window", "AutoFit Window"],
          ["fixed", "Fixed Column Width"]
        ],
        (value) => ({ type: "tableTab", key: "autoFit", value }),
        "autoFit"
      ),
      stack(
        size("height", "Row Height (inches)", "Height"),
        size("width", "Column Width (inches)", "Width")
      ),
      // Icon-only, as Word's Cell Size shows them when the ribbon narrows: with captions the
      // group alone is wider than the room it has at 1280 pixels.
      stack(
        command("Distribute Rows", "rowAbove", "distributeRows", { iconOnly: true }),
        command("Distribute Columns", "columnLeft", "distributeColumns", { iconOnly: true })
      )
    ),
    group(
      "Cell Alignment",
      stack(
        ...["top", "center", "bottom"].map(
          (vertical) => row(
            ...["left", "center", "right"].map((horizontal) => {
              let label = ALIGNMENTS[vertical][horizontal], control = tool(label, horizontal === "left" ? "alignLeft" : horizontal === "right" ? "alignRight" : "alignCenter", {
                type: "tableTab",
                key: "align",
                vertical,
                horizontal
              });
              return control.dataset.tableCommand = "align", control.dataset.vertical = vertical, control;
            })
          )
        )
      ),
      stack(textDirectionMenu(true), command("Cell Margins", "table", "margins"))
    ),
    // Word's Data group: a large Sort beside a column of the other three commands.
    group(
      "Table Data",
      command("Sort Table", "sort", "sort", { large: true, caption: "Sort" }),
      stack(
        command("Repeat Header Rows", "rowAbove", "repeat"),
        command("Convert to Text", "table", "convert"),
        command("Formula", "table", "formula")
      )
    )
  );
}
function buildTablePanels(designPanel, layoutPanel) {
  design(designPanel), layout(layoutPanel);
  for (let panel of [designPanel, layoutPanel])
    for (let group2 of panel.querySelectorAll(":scope > .ribbon-group")) {
      group2.classList.add("dve-table-ribbon-group");
      let caption = document.createElement("span");
      caption.className = "dve-table-group-caption", caption.textContent = group2.dataset.label ?? "", caption.setAttribute("aria-hidden", "true"), group2.append(caption);
    }
}

export { buildTablePanels, syncTableControls };
