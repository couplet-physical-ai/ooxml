import { EXCEL_PROOFING_DEFAULTS, setExcelProofing, saveErrorRules, saveUserSortList, updateUserSortList, deleteUserSortList, importSortListFromRange, openExcelAddIns, excelProofing, userSortLists } from './chunk-ZABE4ABZ.js';
import { CSV_DEFAULTS, readCsvPreferences, CSV_OPTION_KEYS, writeCsvPreferences } from './chunk-FYG2QEIY.js';
import { quickAccessCategory } from './chunk-HE4YSTVP.js';
import { proofingCategory, addInOptionsCategory, macroSettingsSection } from './chunk-UQKR6PXW.js';
import './chunk-E3URSNEH.js';
import { createQuickAccessPreferences, QUICK_ACCESS_DEFAULTS } from './chunk-QXUZVJLI.js';
import './chunk-T6EMGSYR.js';
import { FONT_DOWNLOADS_DEFAULT, DEFAULT_RECOVERY_OPTIONS, recoveryCategory } from './chunk-ZTMS5MDP.js';
import './chunk-NUGU4KG5.js';
import './chunk-5TRTA4XT.js';
import './chunk-5BZ4E2YZ.js';
import './chunk-KT26QDBU.js';
import './chunk-N5B4LMLZ.js';
import './chunk-XWEBDG7R.js';
import { defineOptionsDialog, optionsLabels, userInterfaceSection, personalizeSection, optionText, unavailableCategory } from './chunk-H3QEETLK.js';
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
import { ERROR_RULES, formatRange, parseSortList, parseRange, BUILT_IN_SORT_LISTS } from 'ooxml-core/xlsx';
import { setErrorRules, ribbonTabs, auditState, isMenuSeparator } from 'ooxml-core/xlsx/ui';

function commandsOf(control) {
  switch (control.kind) {
    case "stack":
      return control.controls.flatMap(commandsOf);
    case "separator":
      return [];
    case "menu":
      return control.items.flatMap((item) => isMenuSeparator(item) ? [] : [item.command]);
    case "split":
      return [
        control.command,
        ...control.menu.flatMap((item) => isMenuSeparator(item) ? [] : [item.command])
      ];
    default:
      return [control.command];
  }
}
function renderCustomizeRibbon(pane, host) {
  let { t, commands } = host.ctx, doc = pane.ownerDocument, hidden = new Set(host.hiddenActions()), boxes = [], commit = () => host.setHiddenActions(boxes.filter((box) => !box.input.checked).map((box) => box.id)), seen = /* @__PURE__ */ new Set(), sections = [];
  for (let tab of ribbonTabs()) {
    let section = doc.createElement("section"), title = doc.createElement("h3");
    title.textContent = t(tab.label), section.append(title);
    for (let group of tab.groups) {
      let fieldset = doc.createElement("fieldset");
      fieldset.className = "xve-customize-group";
      let legend = doc.createElement("legend");
      legend.textContent = t(group.label), fieldset.append(legend);
      for (let id of group.controls.flatMap(commandsOf)) {
        let command = commands.get(id);
        if (!command || seen.has(id)) continue;
        seen.add(id);
        let row = doc.createElement("label");
        row.className = "xve-customize-row";
        let input = doc.createElement("input");
        input.type = "checkbox", input.checked = !hidden.has(id), input.addEventListener("change", commit);
        let text = doc.createElement("span");
        text.textContent = t(command.label), row.append(input, text), fieldset.append(row), boxes.push({ id, input });
      }
      fieldset.childElementCount > 1 && section.append(fieldset);
    }
    section.childElementCount > 1 && sections.push(section);
  }
  let note = doc.createElement("p");
  note.className = "xve-options-note", note.textContent = t("Choose which commands the ribbon shows.");
  let reset = doc.createElement("button");
  reset.type = "button", reset.className = "xve-options-action", reset.textContent = t("Reset all customizations"), reset.addEventListener("click", () => {
    for (let box of boxes) box.input.checked = true;
    commit();
  }), pane.replaceChildren(note, reset, ...sections);
}
var NEW_KEY = "new", builtinKey = (i) => `builtin:${i}`, userKey = (i) => `user:${i}`;
function renderCustomListsPane(pane, host) {
  let { ctx } = host, { t } = ctx, doc = pane.ownerDocument, selected = NEW_KEY, heading = doc.createElement("h3");
  heading.textContent = t("Edit Custom Lists");
  let note = doc.createElement("p");
  note.className = "xve-options-note", note.textContent = t("Create lists for use in sorts and fill sequences.");
  let layout = doc.createElement("div");
  layout.className = "xve-custom-lists";
  let listCol = doc.createElement("div");
  listCol.className = "xve-custom-lists-col";
  let listLabel = doc.createElement("label");
  listLabel.textContent = t("Custom lists:");
  let listBox = doc.createElement("select");
  listBox.className = "xve-custom-lists-select", listBox.size = 6, listBox.setAttribute("aria-label", t("Custom lists:")), listCol.append(listLabel, listBox);
  let entriesCol = doc.createElement("div");
  entriesCol.className = "xve-custom-lists-col";
  let entriesLabel = doc.createElement("label");
  entriesLabel.textContent = t("List entries:");
  let entries = doc.createElement("textarea");
  entries.className = "xve-custom-lists-entries", entries.rows = 6, entries.setAttribute("aria-label", t("List entries:")), entries.placeholder = t("Press Enter to separate list entries."), entriesCol.append(entriesLabel, entries);
  let actionsCol = doc.createElement("div");
  actionsCol.className = "xve-custom-lists-actions";
  let saveBtn = doc.createElement("button");
  saveBtn.type = "button", saveBtn.className = "xve-options-action";
  let deleteBtn = doc.createElement("button");
  deleteBtn.type = "button", deleteBtn.className = "xve-options-action", deleteBtn.textContent = t("Delete"), actionsCol.append(saveBtn, deleteBtn), layout.append(listCol, entriesCol, actionsCol);
  let importRow = doc.createElement("div");
  importRow.className = "xve-custom-lists-import";
  let importLabel = doc.createElement("label");
  importLabel.textContent = t("Import list from cells:");
  let importInput = doc.createElement("input");
  importInput.type = "text", importInput.className = "xve-custom-lists-range", importInput.setAttribute("aria-label", t("Import list from cells:"));
  let activeSel = ctx.selection.get().ranges[0];
  importInput.value = activeSel ? formatRange(activeSel) : "A1:A5";
  let importBtn = doc.createElement("button");
  importBtn.type = "button", importBtn.className = "xve-options-action", importBtn.textContent = t("Import"), importRow.append(importLabel, importInput, importBtn);
  let status = doc.createElement("p");
  status.className = "xve-options-note", status.setAttribute("role", "status");
  let syncEditor = () => {
    let users = userSortLists();
    if (selected === NEW_KEY) {
      entries.value = "", entries.readOnly = false, saveBtn.textContent = t("Add"), saveBtn.disabled = false, deleteBtn.disabled = true;
      return;
    }
    if (selected.startsWith("builtin:")) {
      let idx = Number(selected.slice(8));
      entries.value = (BUILT_IN_SORT_LISTS[idx] ?? []).join(`
`), entries.readOnly = true, saveBtn.textContent = t("Add"), saveBtn.disabled = true, deleteBtn.disabled = true;
      return;
    }
    if (selected.startsWith("user:")) {
      let idx = Number(selected.slice(5));
      entries.value = (users[idx] ?? []).join(`
`), entries.readOnly = false, saveBtn.textContent = t("Save"), saveBtn.disabled = false, deleteBtn.disabled = false;
    }
  }, rebuildList = () => {
    let users = userSortLists();
    listBox.replaceChildren();
    let addOpt = (value, label) => {
      let opt = doc.createElement("option");
      opt.value = value, opt.textContent = label, listBox.append(opt);
    };
    if (addOpt(NEW_KEY, t("NEW LIST")), BUILT_IN_SORT_LISTS.forEach((items, i) => addOpt(builtinKey(i), items.join(", "))), users.forEach((items, i) => addOpt(userKey(i), items.join(", "))), selected.startsWith("user:")) {
      let idx = Number(selected.slice(5));
      (idx < 0 || idx >= users.length) && (selected = NEW_KEY);
    }
    listBox.value = selected, syncEditor();
  };
  listBox.addEventListener("change", () => {
    selected = listBox.value, status.textContent = "", syncEditor();
  }), saveBtn.addEventListener("click", () => {
    let items = parseSortList(entries.value);
    if (items.length === 0) {
      status.textContent = t("Enter at least one list entry.");
      return;
    }
    if (selected === NEW_KEY) {
      let idx = saveUserSortList(items);
      idx >= 0 && (selected = userKey(idx));
    } else if (selected.startsWith("user:")) {
      let idx = Number(selected.slice(5));
      updateUserSortList(idx, items);
    }
    status.textContent = "", rebuildList();
  }), deleteBtn.addEventListener("click", () => {
    if (!selected.startsWith("user:")) return;
    let idx = Number(selected.slice(5));
    deleteUserSortList(idx) && (selected = NEW_KEY, status.textContent = "", rebuildList());
  }), importBtn.addEventListener("click", () => {
    let raw = importInput.value.trim().replace(/\$/g, ""), range = parseRange(raw), sheet = ctx.workbook()?.sheets[ctx.activeSheet()];
    if (!range || !sheet) {
      status.textContent = t("Enter a valid cell range such as A1:A5.");
      return;
    }
    let items = importSortListFromRange(sheet, range);
    if (items.length === 0) {
      status.textContent = t("The selected range has no text or number entries to import.");
      return;
    }
    let idx = saveUserSortList(items);
    idx >= 0 && (selected = userKey(idx), status.textContent = "", rebuildList());
  }), rebuildList(), pane.replaceChildren(heading, note, layout, importRow, status);
}

// src/xlsx/backstage/options-trust.ts
var FONT_DOWNLOADS_OPTION = "allowFontDownloads";
function trustCategory(context, locked, locale, macrosDisabled) {
  let { t } = context;
  return {
    id: "trust",
    label: t("Trust Center"),
    description: t("Help keep your documents safe and secure."),
    sections: [
      {
        id: "trustSettings",
        title: t("Security settings"),
        description: t(
          "These settings help keep the content you open safe. We recommend the defaults."
        ),
        controls: [
          {
            kind: "toggle",
            key: FONT_DOWNLOADS_OPTION,
            label: t("Download fonts that are not installed or embedded (Google Fonts)"),
            info: t(
              "When on, your browser contacts fonts.googleapis.com and fonts.gstatic.com (or the font server your organisation set up) to get missing fonts. When off, text uses installed, embedded or substitute fonts, so line breaks can differ from Excel."
            ),
            ...locked ? { disabled: t("This setting is managed by your organization") } : {}
          }
        ]
      },
      macroSettingsSection(locale, macrosDisabled)
    ]
  };
}

// src/xlsx/backstage/options-data.ts
var CONVERSION_LABELS = {
  leadingZeros: "Remove leading zeros from numbers (00123)",
  longNumbers: "Convert numbers with more than 15 digits",
  scientific: "Convert scientific notation (123E5)",
  letterDates: "Convert text such as JAN1 to dates",
  reportConversions: "Report conversions that change imported values"
};
function dataCategory({ t }) {
  return {
    id: "data",
    label: t("Data"),
    description: t("Choose how Excel reads text and CSV files."),
    sections: [
      {
        id: "csv-conversions",
        title: t("Automatic data conversion"),
        description: t("Turn off a conversion to keep matching values as text."),
        controls: CSV_OPTION_KEYS.filter((key) => key !== "reportConversions").map((key) => ({
          kind: "toggle",
          key,
          label: t(CONVERSION_LABELS[key])
        }))
      },
      {
        id: "csv-warnings",
        title: t("Import warnings"),
        controls: [
          {
            kind: "toggle",
            key: "reportConversions",
            label: t(CONVERSION_LABELS.reportConversions)
          }
        ]
      }
    ]
  };
}
function applyDataOptions(values, changed) {
  if (!changed.some((key) => Object.hasOwn(CSV_DEFAULTS, key))) return;
  let preferences = readCsvPreferences();
  for (let key of CSV_OPTION_KEYS) {
    let value = values[key];
    changed.includes(key) && typeof value == "boolean" && (preferences[key] = value);
  }
  writeCsvPreferences(preferences);
}

// src/xlsx/backstage/options-dialog.ts
var LANGUAGES = [
  ["en", "English"],
  ["fr", "Fran\xE7ais"],
  ["de", "Deutsch"],
  ["es", "Espa\xF1ol"],
  ["zh-CN", "\u7B80\u4F53\u4E2D\u6587"]
], DEFAULT_ITERATIONS = 100, DEFAULT_MAX_CHANGE = 1e-3, DIRECT_KEYS = ["locale", "theme", "author", "calculation"], RULE_LABELS = {
  "error-value": "Cells containing formulas that result in an error",
  "calculated-column": "Inconsistent calculated column formula in tables",
  "two-digit-text-year": "Cells containing years represented as 2 digits",
  "number-as-text": "Numbers formatted as text or preceded by an apostrophe",
  "inconsistent-formula": "Formulas inconsistent with other formulas in the region",
  "omits-adjacent-cells": "Formulas which omit cells in a region",
  "unlocked-formula": "Unlocked cells containing formulas",
  "empty-cell-reference": "Formulas referring to empty cells",
  "list-data-validation": "Data entered in a table is invalid"
}, ruleKey = (rule) => "rule:" + rule, ITERATION_KEYS = ["iterate", "iterationCount", "iterationDelta"];
function excelCategories(context, host, quickAccess) {
  let { t } = context;
  return [
    {
      id: "general",
      label: t("General"),
      description: optionText(context, "General options for working with {product}."),
      sections: [
        userInterfaceSection(context),
        personalizeSection(
          context,
          [
            { kind: "text", key: "author", label: t("User name"), maxLength: 64 },
            {
              kind: "select",
              key: "theme",
              label: t("Office Theme"),
              choices: [
                { value: "auto", label: t("Automatic") },
                { value: "light", label: t("Light") },
                { value: "dark", label: t("Dark") }
              ]
            }
          ],
          t("Options apply to this editor and are not stored between sessions.")
        )
      ]
    },
    {
      id: "formulas",
      label: t("Formulas"),
      description: t(
        "Change options related to formula calculation, performance, and error handling."
      ),
      sections: [
        {
          id: "calculation",
          title: t("Calculation options"),
          controls: [
            {
              kind: "select",
              key: "calculation",
              label: t("Workbook calculation"),
              info: t("Manual: formulas recalculate when you press F9 (Calculate Now)."),
              choices: [
                { value: "automatic", label: t("Automatic") },
                { value: "manual", label: t("Manual") }
              ]
            },
            {
              kind: "toggle",
              key: "iterate",
              label: t("Enable iterative calculation"),
              info: t(
                "Circular references are recalculated up to the maximum iterations, stopping once no cell changes by more than the maximum change."
              )
            },
            {
              kind: "number",
              key: "iterationCount",
              label: t("Maximum iterations"),
              min: 1,
              max: 32767,
              indent: true,
              enabledBy: "iterate"
            },
            {
              kind: "number",
              key: "iterationDelta",
              label: t("Maximum change"),
              min: 0,
              max: 1e3,
              step: 1e-3,
              indent: true,
              enabledBy: "iterate"
            }
          ]
        },
        {
          id: "error-checking",
          title: t("Error Checking Rules"),
          controls: ERROR_RULES.map((rule) => ({
            kind: "toggle",
            key: ruleKey(rule),
            label: t(RULE_LABELS[rule])
          }))
        },
        {
          id: "working",
          title: t("Working with formulas"),
          controls: [{ kind: "toggle", key: "r1c1", label: t("R1C1 reference style") }]
        }
      ]
    },
    dataCategory(context),
    proofingCategory(context, EXCEL_PROOFING_DEFAULTS, {
      key: "spellCheck",
      info: "Uses your browser's spell checker while you edit."
    }),
    recoveryCategory(t),
    {
      id: "language",
      label: t("Language"),
      description: t("Set the Office Language Preferences."),
      sections: [
        {
          id: "display-language",
          title: t("Office display language"),
          description: t("Choose the language for menus, buttons and messages."),
          controls: [
            {
              kind: "select",
              key: "locale",
              label: t("Display language"),
              choices: LANGUAGES.map(([value, label]) => ({ value, label }))
            }
          ]
        }
      ]
    },
    unavailableCategory(context, "accessibility"),
    {
      id: "advanced",
      label: t("Advanced"),
      description: t("Create lists for use in sorts and fill sequences."),
      sections: [],
      custom: true
    },
    {
      id: "ribbon",
      label: t("Customize Ribbon"),
      description: t("Customize the Ribbon and keyboard shortcuts."),
      sections: [],
      custom: true
    },
    quickAccessCategory(t, quickAccess),
    addInOptionsCategory(host.ctx.locale(), t, () => openExcelAddIns(host.ctx, "myAddIns")),
    trustCategory(
      context,
      host.options().fontDownloadsLocked === true,
      host.ctx.locale(),
      host.ctx.host.hasAttribute("disable-macros")
    )
  ];
}
function dialogValues(host) {
  let current = host.options();
  return {
    locale: current.locale,
    theme: current.theme === "light" || current.theme === "dark" ? current.theme : "auto",
    author: current.author,
    calculation: current.calculation,
    r1c1: current.r1c1 === true,
    ...excelProofing(host.ctx),
    iterate: !!current.iteration,
    iterationCount: current.iteration?.count ?? DEFAULT_ITERATIONS,
    iterationDelta: current.iteration?.delta ?? DEFAULT_MAX_CHANGE,
    ...readCsvPreferences(),
    [FONT_DOWNLOADS_OPTION]: current.allowFontDownloads ?? FONT_DOWNLOADS_DEFAULT,
    ...Object.fromEntries(
      ERROR_RULES.map((rule) => [ruleKey(rule), auditState(host.ctx).rules.includes(rule)])
    )
  };
}
function iterationOf(values) {
  if (values.iterate === true)
    return {
      count: Number(values.iterationCount) || DEFAULT_ITERATIONS,
      delta: Number(values.iterationDelta)
    };
}
function createExcelOptions(host) {
  let { ctx } = host, doc = ctx.host.ownerDocument;
  defineOptionsDialog();
  let element = doc.createElement("office-ui-options-dialog");
  element.className = "xve-options";
  let ribbon = doc.createElement("div");
  ribbon.slot = "pane-ribbon";
  let advanced = doc.createElement("div");
  advanced.slot = "pane-advanced", element.append(ribbon, advanced);
  let context = { product: "Excel", t: (text) => ctx.t(text) }, quickAccess = host.quickAccess ?? createQuickAccessPreferences(doc, "xlsx", () => false), hiddenOnOpen = [], build = () => {
    element.setAttribute("heading", ctx.t("Options")), element.labels = optionsLabels(context), element.categories = excelCategories(context, host, quickAccess), element.values = { ...dialogValues(host), ...host.recovery?.options, ...quickAccess.values }, element.defaults = {
      ...DEFAULT_RECOVERY_OPTIONS,
      ...QUICK_ACCESS_DEFAULTS,
      theme: "auto",
      calculation: "automatic",
      r1c1: false,
      ...EXCEL_PROOFING_DEFAULTS,
      iterate: false,
      iterationCount: DEFAULT_ITERATIONS,
      iterationDelta: DEFAULT_MAX_CHANGE,
      ...CSV_DEFAULTS,
      // A host-locked toggle keeps the host's value.
      [FONT_DOWNLOADS_OPTION]: host.options().fontDownloadsLocked === true ? host.options().allowFontDownloads === true : FONT_DOWNLOADS_DEFAULT,
      ...Object.fromEntries(
        ERROR_RULES.map((rule) => [ruleKey(rule), rule !== "empty-cell-reference"])
      )
    };
  };
  element.addEventListener("office-options-change", (event) => {
    let { values, changed } = event.detail;
    host.recovery?.apply(values, changed), quickAccess.apply(values, changed) && host.refreshQuickAccess?.();
    for (let key of DIRECT_KEYS)
      changed.includes(key) && host.setOption(key, String(values[key]));
    if (applyDataOptions(values, changed), changed.some((key) => Object.hasOwn(EXCEL_PROOFING_DEFAULTS, key)) && setExcelProofing(ctx, {
      spellCheck: values.spellCheck === true,
      commonTypos: values.commonTypos === true,
      symbols: values.symbols === true
    }), changed.some((key) => key.startsWith("rule:"))) {
      let rules = ERROR_RULES.filter((rule) => values[ruleKey(rule)] === true);
      saveErrorRules(rules), setErrorRules(ctx, rules);
    }
    changed.some((key) => ITERATION_KEYS.includes(key)) && host.setOption("iteration", iterationOf(values)), changed.includes("r1c1") && host.setOption("r1c1", values.r1c1 === true), changed.includes(FONT_DOWNLOADS_OPTION) && host.options().fontDownloadsLocked !== true && host.setOption("allowFontDownloads", values[FONT_DOWNLOADS_OPTION] === true), build();
  }), element.addEventListener("office-options-cancel", () => {
    hiddenOnOpen.join() !== host.hiddenActions().join() && host.setHiddenActions([...hiddenOnOpen]);
  });
  for (let name of ["office-options-change", "office-options-cancel"])
    element.addEventListener(name, () => setTimeout(() => host.close(), 0));
  return {
    element,
    show(category = "general") {
      build(), hiddenOnOpen = [...host.hiddenActions()], renderCustomizeRibbon(ribbon, host), renderCustomListsPane(advanced, host), element.category = category, element.show();
    },
    relocalize: build
  };
}

export { createExcelOptions };
