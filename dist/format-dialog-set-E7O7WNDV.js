import { CAPTION_LABELS, applyBordersAndShading, readDropCap, readClipboardContents, selectedTextBox, readBordersAndShading, insertCaption, setDropCap, applyCustomList, pastePayload, updateTextBox, insertTextBox, seqLabelOf } from './chunk-AQKPCMVE.js';
import { applyCellBorderSettings, tableBorderContext, readCellFill, readCellBorderSettings } from './chunk-BO7GNTYD.js';
import { bookmarkNameProblem, MAX_BOOKMARK_LENGTH, addBookmark, deleteBookmark, goToBookmark, readFontFormat, readParagraphFormat, listBookmarks, applyFontFormat, applyParagraphFormat, bookmarkRanges, setBookmark } from './chunk-XWL74VPF.js';
import { canExecuteTableCommand, splitTarget, executeTableCommand } from './chunk-GQ6ZFMWB.js';
import './chunk-K4FGM2B5.js';
import './chunk-FYS4BTHB.js';
import './chunk-MXVJ7MH6.js';
import './chunk-FTEAWTG2.js';
import './chunk-PHLBU5RE.js';
import './chunk-JNQGRNCT.js';
import './chunk-SJPO6FLV.js';
import './chunk-FU4VYB3J.js';
import './chunk-KDY46UHK.js';
import { focusView } from './chunk-PZBPXGA7.js';
import { setShapeText, selectedShape } from './chunk-CBKCDKX5.js';
import { tablePropertiesContext, applyTableProperties } from './chunk-IGOO5A6Z.js';
import { FONT_FAMILIES, fontFamilyItems, parseFontSize, parseFontFamily } from './chunk-LACM3QU7.js';
import './chunk-OWNZK2S2.js';
import './chunk-SSC5GBMW.js';
import { schema } from './chunk-QGWYIPRI.js';
import { createDialogShell, dialogActions, onDialogDismiss, isDialogOpen, localizeDialog, setDialogOpen } from './chunk-3KBFP3ZH.js';
import { textInput, checkbox, dialogButton, labelled, selectOf, fieldset, row, numberInput, listInput, setTriState } from './chunk-YWXTCBDD.js';
import { openColorGridPopover } from './chunk-BIMWSURU.js';
import { closeRibbonPopover } from './chunk-YT74G3VA.js';
import './chunk-AIVGOBMC.js';
import './chunk-KGFONXPF.js';
import { localizeElement, translate } from './chunk-Z7YCQDRB.js';
import './chunk-H5AT22L4.js';
import './chunk-XDXV6CB6.js';
import './chunk-NAKEBNZ7.js';
import './chunk-IQYJ42MR.js';
import './chunk-47WTSTKU.js';
import './chunk-H3QEETLK.js';
import './chunk-TZ2VVY2T.js';
import './chunk-SYGHA7SR.js';
import './chunk-2TCULM42.js';
import './chunk-CKDVQ2AH.js';
import './chunk-U4YVPWTS.js';
import { createDialogSession } from './chunk-TETCYCAV.js';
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
import { equalColumnDraft, readColumnDraft, ensureListDefinition, resolveNumberingLevel, PAGE_SIZE_OPTIONS, PAGE_SIZES, readPageSetup, columnTextWidth, validColumnDraft, twips, signedTwips, formatListNumber, validatePageSetup, presetOf, changeColumnWidth, changeColumnGap, LIGATURE_VALUES, effectiveTextScalePercent, isLigatures, headingLevel } from 'ooxml-core/docx';
import { controlAtSelection, nodeNumbering, borderThemeReference, setReviewRecordingPreferences, updateControlProperties, borderThemeFields, ligatureCss } from 'ooxml-core/docx/ui';
import { closeHistory } from 'prosemirror-history';

// src/docx/bookmark-dialog.ts
var MESSAGES = {
  empty: "Type a name for the bookmark.",
  start: "A bookmark name must begin with a letter.",
  characters: "A bookmark name can contain only letters, numbers and underscores.",
  length: `A bookmark name can be up to ${MAX_BOOKMARK_LENGTH} characters.`
};
function radio(group, label) {
  let choice = checkbox(label);
  return choice.input.type = "radio", choice.input.name = group, choice;
}
var dialogs = 0;
function createBookmarkDialog(getView) {
  let element = createDialogShell("Bookmark", "dve-format-dialog dve-bookmark-dialog"), name = textInput(), list = document.createElement("select");
  list.size = 6;
  let group = `dve-bookmark-sort-${++dialogs}`, byName = radio(group, "Name"), byLocation = radio(group, "Location");
  byName.input.checked = true;
  let sort = document.createElement("div");
  sort.className = "dve-dialog-row dve-bookmark-sort", sort.setAttribute("role", "radiogroup"), sort.setAttribute("aria-label", "Sort by");
  let sortLabel = document.createElement("span");
  sortLabel.textContent = "Sort by", sort.append(sortLabel, byName.wrapper, byLocation.wrapper);
  let hidden = checkbox("Hidden bookmarks"), message = document.createElement("p");
  message.className = "dve-dialog-message", message.setAttribute("role", "status");
  let add = dialogButton("Add", true), remove = dialogButton("Delete"), goTo = dialogButton("Go to"), close = dialogButton("Close"), actions = dialogActions(remove, goTo, close, add);
  element.append(
    labelled("Bookmark name", name),
    labelled("Bookmarks", list),
    sort,
    hidden.wrapper,
    message,
    actions
  );
  let locale = "en", content = [...element.childNodes];
  element.replaceChildren();
  let say = (text) => {
    message.textContent = text, localizeElement(message, locale);
  }, refresh = () => {
    let view = getView(), names = view ? listBookmarks(view, {
      order: byLocation.input.checked ? "location" : "name",
      hidden: hidden.input.checked
    }) : [];
    list.replaceChildren(...names.map((n) => new Option(n, n)));
    let selected = names.includes(name.value) ? name.value : "";
    list.value = selected;
    let problem = bookmarkNameProblem(name.value);
    add.disabled = !!problem || !view?.editable, remove.disabled = !selected || !view?.editable, goTo.disabled = !selected;
  }, hide = () => {
    setDialogOpen(element, false), element.replaceChildren(), focusView(getView());
  };
  name.addEventListener("input", () => {
    let problem = bookmarkNameProblem(name.value);
    say(problem && name.value ? MESSAGES[problem] : ""), refresh();
  });
  for (let input of [byName.input, byLocation.input, hidden.input])
    input.addEventListener("change", refresh);
  return list.addEventListener("change", () => {
    name.value = list.value, say(""), refresh();
  }), add.addEventListener("click", () => {
    let view = getView();
    if (!view) return;
    let result = addBookmark(view, name.value);
    result === "added" || result === "moved" ? hide() : result !== "unavailable" && say(MESSAGES[result]);
  }), remove.addEventListener("click", () => {
    let view = getView();
    view && deleteBookmark(view, list.value) && (name.value = "", say(""), refresh());
  }), goTo.addEventListener("click", () => {
    let view = getView();
    view && goToBookmark(view, list.value);
  }), close.addEventListener("click", hide), onDialogDismiss(element, hide), element.addEventListener("keydown", (event) => {
    event.key === "Enter" && event.target === name && !add.disabled && (event.preventDefault(), add.click());
  }), {
    element,
    open() {
      getView() && (element.replaceChildren(...content), localizeDialog(element, locale), name.value = "", say(""), refresh(), setDialogOpen(element, true), name.focus());
    },
    close: hide,
    setLocale(next) {
      locale = next;
    },
    get isOpen() {
      return isDialogOpen(element);
    }
  };
}

// src/docx/dialog-color-field.ts
function dialogColorField(label) {
  let input = Object.assign(document.createElement("input"), { type: "color" }), element = labelled(label, input), box = document.createElement("span");
  box.className = "dve-color-field";
  let menu = document.createElement("button");
  menu.type = "button", menu.className = "dve-color-field-menu", menu.setAttribute("aria-label", "Theme Colors"), menu.setAttribute("aria-haspopup", "true"), menu.setAttribute("aria-expanded", "false"), menu.textContent = "\u25BE", input.replaceWith(box), box.append(input, menu);
  let picking = false, field = {
    element,
    input,
    menu,
    theme: void 0,
    get disabled() {
      return input.disabled;
    },
    set disabled(value) {
      input.disabled = value, menu.disabled = value;
    },
    set(hex, theme) {
      input.value = hex, field.theme = theme;
    }
  };
  return input.addEventListener("input", () => {
    picking || (field.theme = void 0);
  }), menu.addEventListener(
    "click",
    () => openColorGridPopover(menu, (value, theme) => {
      /^#[0-9a-f]{6}$/i.test(value) && (picking = true, input.value = value.toLowerCase(), input.dispatchEvent(new Event("input", { bubbles: true })), input.dispatchEvent(new Event("change", { bubbles: true })), picking = false, field.theme = theme, menu.focus());
    })
  ), field;
}

// src/docx/borders-dialog.ts
var WIDTHS = [
  ["2", "\xBC pt"],
  ["4", "\xBD pt"],
  ["6", "\xBE pt"],
  ["8", "1 pt"],
  ["12", "1\xBD pt"],
  ["18", "2\xBC pt"],
  ["24", "3 pt"],
  ["36", "4\xBD pt"],
  ["48", "6 pt"]
];
function createBordersDialog(getView) {
  let element = createDialogShell("Borders and Shading", "dve-format-dialog dve-borders-dialog"), sides2 = {
    top: checkbox("Top"),
    bottom: checkbox("Bottom"),
    left: checkbox("Left"),
    right: checkbox("Right")
  }, inside = { insideH: checkbox("Inside horizontal"), insideV: checkbox("Inside vertical") }, scope = selectOf([
    ["paragraph", "Paragraph"],
    ["cell", "Cell"],
    ["table", "Table"]
  ]), style = selectOf([
    ["single", "Single"],
    ["double", "Double"],
    ["dotted", "Dotted"],
    ["dashed", "Dashed"]
  ]), width = selectOf(WIDTHS), colorField = dialogColorField("Color"), color = colorField.input, automatic = checkbox("Automatic"), fillField = dialogColorField("Fill"), fill = fillField.input, noFill = checkbox("No Color"), ok = dialogButton("OK", true), cancel = dialogButton("Cancel"), actions = dialogActions(cancel, ok);
  element.append(
    fieldset(
      "Borders",
      labelled("Apply to", scope),
      row(...Object.values(sides2).map((side) => side.wrapper)),
      row(inside.insideH.wrapper, inside.insideV.wrapper),
      row(labelled("Style", style), labelled("Width", width)),
      row(colorField.element, automatic.wrapper)
    ),
    fieldset("Shading", row(fillField.element, noFill.wrapper)),
    actions
  );
  let locale = "en", fillChanged = false, content = [...element.childNodes];
  element.replaceChildren();
  let loadParagraph = (view) => {
    let current = readBordersAndShading(view.state);
    for (let [name, box] of Object.entries(sides2))
      box.input.checked = !!current.sides[name];
    style.value = current.style, width.value = WIDTHS.some(([value]) => value === String(current.sizeEighthPoints)) ? String(current.sizeEighthPoints) : "4", automatic.input.checked = current.color === null, colorField.set(current.color ?? "#000000", current.colorTheme), noFill.input.checked = current.fill === null, fillField.set(current.fill ?? "#ffff00", current.fillTheme);
  }, inTable = () => {
    let view = getView();
    return !!(view && tableBorderContext(view.state));
  }, show = () => {
    let view = getView();
    if (!view) return;
    let cells = scope.value !== "paragraph";
    if (inside.insideH.wrapper.hidden = !cells, inside.insideV.wrapper.hidden = !cells, cells || loadParagraph(view), fillChanged = false, noFill.input.indeterminate = false, cells) {
      let current = readCellFill(
        tableBorderContext(view.state),
        view.state,
        scope.value
      );
      noFill.input.checked = current === null, noFill.input.indeterminate = current === void 0, fillField.set(current ?? "#ffff00");
      let read = readCellBorderSettings(view.state, scope.value);
      if (!read) return;
      for (let [name, box] of Object.entries(sides2))
        box.input.checked = !!read.sides[name];
      inside.insideH.input.checked = !!read.sides.insideH, inside.insideV.input.checked = !!read.sides.insideV, style.value = ["single", "double", "dotted", "dashed"].includes(read.pen.style) ? read.pen.style : "single", width.value = WIDTHS.some(([value]) => value === String(read.pen.sizeEighthPoints)) ? String(read.pen.sizeEighthPoints) : "4", automatic.input.checked = !read.pen.color, colorField.set(read.pen.color ?? "#000000", read.pen.theme);
    }
    syncDisabled();
  };
  scope.addEventListener("change", show);
  let syncDisabled = () => {
    colorField.disabled = automatic.input.checked, fillField.disabled = noFill.input.checked;
  };
  automatic.input.addEventListener("change", syncDisabled), noFill.input.addEventListener("change", () => {
    fillChanged = true, syncDisabled();
  }), fill.addEventListener("input", () => {
    fillChanged = true, noFill.input.checked = false, noFill.input.indeterminate = false, syncDisabled();
  });
  let hide = () => {
    closeRibbonPopover(element), setDialogOpen(element, false), element.replaceChildren(), focusView(getView());
  };
  return ok.addEventListener("click", () => {
    let view = getView();
    if (!view) return;
    if (scope.value !== "paragraph") {
      let cellSettings = {
        scope: scope.value,
        ...fillChanged ? { fill: noFill.input.checked ? null : fill.value } : {},
        ...fillChanged && !noFill.input.checked && fillField.theme ? { fillTheme: fillField.theme } : {},
        sides: {
          ...Object.fromEntries(
            Object.entries(sides2).map(([name, box]) => [name, box.input.checked])
          ),
          insideH: inside.insideH.input.checked,
          insideV: inside.insideV.input.checked
        },
        pen: {
          style: style.value,
          sizeEighthPoints: Number(width.value),
          ...automatic.input.checked ? {} : {
            color: color.value,
            ...colorField.theme ? { theme: colorField.theme } : {}
          }
        }
      };
      applyCellBorderSettings(view, cellSettings), hide();
      return;
    }
    let settings = {
      sides: Object.fromEntries(
        Object.entries(sides2).map(([name, box]) => [name, box.input.checked])
      ),
      style: style.value,
      sizeEighthPoints: Number(width.value),
      color: automatic.input.checked ? null : color.value,
      fill: noFill.input.checked ? null : fill.value,
      colorTheme: automatic.input.checked ? void 0 : colorField.theme,
      ...noFill.input.checked ? {} : { fillTheme: fillField.theme }
    };
    applyBordersAndShading(view, settings), hide();
  }), cancel.addEventListener("click", hide), onDialogDismiss(element, hide), {
    element,
    open() {
      let view = getView();
      if (!view) return;
      element.replaceChildren(...content), localizeDialog(element, locale);
      let tabled = inTable();
      scope.parentElement.hidden = !tabled, scope.value = tabled ? "cell" : "paragraph", loadParagraph(view), show(), ok.disabled = !view.editable, setDialogOpen(element, true), sides2.top.input.focus();
    },
    close: hide,
    setLocale(next) {
      locale = next;
    },
    get isOpen() {
      return isDialogOpen(element);
    }
  };
}

// src/docx/caption-dialog.ts
function captionStyle(model) {
  return Object.values(model.paragraphStyles?.styles ?? {}).find(
    (style) => /^caption$/i.test(style.id) || /^caption$/i.test(style.name ?? "")
  )?.id;
}
function createCaptionDialog(getView, getModel) {
  let element = createDialogShell("Insert caption", "dve-format-dialog dve-caption-dialog"), label = selectOf(CAPTION_LABELS.map((name) => [name, name])), text = textInput(), position = selectOf([
    ["below", "Below selected item"],
    ["above", "Above selected item"]
  ]), cancel = dialogButton("Cancel"), confirm = dialogButton("OK", true), actions = dialogActions(cancel, confirm);
  element.append(
    labelled("Label", label),
    labelled("Caption", text),
    labelled("Position", position),
    actions
  );
  let locale = "en", content = [...element.childNodes];
  element.replaceChildren();
  let hide = () => {
    setDialogOpen(element, false), element.replaceChildren(), focusView(getView());
  };
  label.addEventListener("change", () => {
    position.value = label.value === "Table" ? "above" : "below";
  });
  let submit = () => {
    let view = getView(), style = captionStyle(getModel());
    view && insertCaption(view, {
      label: label.value,
      labelText: translate(locale, label.value),
      text: text.value,
      position: position.value === "above" ? "above" : "below",
      ...style ? { style } : {}
    }), hide();
  };
  return cancel.addEventListener("click", hide), confirm.addEventListener("click", submit), onDialogDismiss(element, hide), element.addEventListener("keydown", (event) => {
    event.key === "Enter" && event.target instanceof HTMLInputElement && (event.preventDefault(), submit());
  }), {
    element,
    open() {
      getView()?.editable && (element.replaceChildren(...content), localizeDialog(element, locale), label.value = "Figure", position.value = "below", text.value = "", setDialogOpen(element, true), text.focus());
    },
    close: hide,
    setLocale(next) {
      locale = next;
    },
    get isOpen() {
      return isDialogOpen(element);
    }
  };
}

// src/docx/cells-dialog.ts
var CHOICES = {
  delete: [
    ["Shift cells left", "deleteCellsLeft"],
    ["Shift cells up", "deleteCellsUp"],
    ["Delete entire row", "deleteRow"],
    ["Delete entire column", "deleteColumn"]
  ],
  insert: [
    ["Shift cells right", "insertCellsRight"],
    ["Shift cells down", "insertCellsDown"],
    ["Insert entire row", "rowBefore"],
    ["Insert entire column", "columnBefore"]
  ]
};
function createCellsDialog(kind, viewOf) {
  let title = kind === "delete" ? "Delete cells" : "Insert cells", element = createDialogShell(title, "dve-format-dialog"), radios = CHOICES[kind].map(([label, command]) => {
    let wrapper = document.createElement("label");
    wrapper.className = "dve-dialog-check";
    let input = document.createElement("input");
    input.type = "radio", input.name = `dve-${kind}-cells`, input.setAttribute("aria-label", label);
    let text = document.createElement("span");
    return text.textContent = label, wrapper.append(input, text), { wrapper, input, command };
  }), cancel = dialogButton("Cancel"), ok = dialogButton("OK", true), content = [
    fieldset(title, ...radios.map(({ wrapper }) => wrapper)),
    dialogActions(cancel, ok)
  ], locale = "en", chosen = () => radios.find(({ input }) => input.checked && !input.disabled)?.command, hide = () => {
    setDialogOpen(element, false), element.replaceChildren(), viewOf()?.focus();
  }, submit = () => {
    let view = viewOf(), command = chosen();
    view && command && executeTableCommand(view, command) && hide();
  };
  return cancel.addEventListener("click", hide), ok.addEventListener("click", submit), onDialogDismiss(element, hide), element.addEventListener("keydown", (event) => {
    event.key === "Enter" && event.target instanceof HTMLInputElement && (event.preventDefault(), submit());
  }), {
    element,
    close: hide,
    setLocale(next) {
      locale = next;
    },
    get isOpen() {
      return isDialogOpen(element);
    },
    open() {
      let view = viewOf();
      if (!view?.editable) return;
      element.replaceChildren(...content), localizeDialog(element, locale);
      for (let { input, command } of radios)
        input.checked = false, input.disabled = !canExecuteTableCommand(view, command);
      let first = radios.find(({ input }) => !input.disabled);
      first && (first.input.checked = true), ok.disabled = !first, setDialogOpen(element, true), (first?.input ?? cancel).focus();
    }
  };
}
function createColumnsDialog(host) {
  let element = createDialogShell("Columns", "dve-format-dialog"), count = numberInput(1, 45, 1), footnoteCount = numberInput(0, 2147483647, 1), gap = numberInput(0, 22, 0.01), width = document.createElement("output"), equal = checkbox("Equal column width"), separator = checkbox("Line between"), individual = document.createElement("div");
  individual.style.maxHeight = "240px", individual.style.overflow = "auto";
  let message = document.createElement("p");
  message.setAttribute("role", "alert");
  let cancel = dialogButton("Cancel"), ok = dialogButton("OK", true), actions = dialogActions(cancel, ok), content = [
    fieldset(
      "Columns",
      labelled("Number of columns", count),
      labelled("Footnote columns (0 matches section)", footnoteCount),
      row(labelled("Column width (inches)", width), labelled("Column spacing (inches)", gap)),
      equal.wrapper,
      separator.wrapper,
      individual
    ),
    message,
    actions
  ], locale = "en", source, draft = { widths: [], gaps: [] }, controls = [], total = () => source ? columnTextWidth(source, host.gutterAtTop?.()) : 0, validCount = () => count.value !== "" && Number.isInteger(Number(count.value)) && Number(count.value) >= 1 && Number(count.value) <= 45, validate = () => {
    gap.disabled = !equal.input.checked || Number(count.value) === 1, individual.hidden = equal.input.checked;
    let number = Number(count.value), spacing = Math.round(Number(gap.value) * 1440), size = (total() - spacing * (number - 1)) / number;
    width.value = equal.input.checked && Number.isFinite(size) ? (size / 1440).toFixed(3) : "\u2014";
    let valid = validCount() && footnoteCount.value !== "" && Number.isInteger(Number(footnoteCount.value)) && Number(footnoteCount.value) >= 0 && Number(footnoteCount.value) <= 2147483647 && (equal.input.checked ? gap.value !== "" && Number.isFinite(spacing) && spacing >= 0 && spacing <= 31680 && size >= 720 : draft.widths.length === number && validColumnDraft(draft, total()) && controls.every((control) => control.width.value !== "" && control.gap.value !== ""));
    return message.textContent = valid ? "" : "Enter whole columns and spacing that leaves at least 0.5 inch for each column.", localizeElement(message, locale), ok.disabled = !valid, valid;
  }, refreshControls = (except) => {
    controls.forEach((control, i) => {
      control.width !== except && (control.width.value = String(Math.round(draft.widths[i] / 1440 * 1e3) / 1e3)), control.gap !== except && (control.gap.value = String(Math.round(draft.gaps[i] / 1440 * 1e3) / 1e3));
    });
  }, renderIndividual = () => {
    controls = draft.widths.map((_, i) => {
      let columnWidth = numberInput(0.5, 22, 1e-3), columnGap = numberInput(0, 22, 1e-3);
      columnGap.disabled = i === draft.widths.length - 1;
      let title = document.createElement("strong");
      title.textContent = `${translate(locale, "Column")} ${i + 1}`;
      let pair = row(
        labelled("Column width (inches)", columnWidth),
        labelled("Column spacing (inches)", columnGap)
      ), group = document.createElement("div");
      group.setAttribute("role", "group"), group.setAttribute("aria-label", title.textContent), group.append(title, pair);
      let edit = (input, apply) => {
        input.value !== "" && Number.isFinite(Number(input.value)) && (apply(Math.round(Number(input.value) * 1440)), refreshControls(input)), validate();
      };
      return columnWidth.addEventListener(
        "input",
        () => edit(columnWidth, (value) => changeColumnWidth(draft, i, value))
      ), columnGap.addEventListener(
        "input",
        () => edit(columnGap, (value) => changeColumnGap(draft, i, value))
      ), { width: columnWidth, gap: columnGap, group };
    }), individual.replaceChildren(...controls.map((control) => control.group)), localizeElement(individual, locale), refreshControls();
  };
  count.addEventListener("input", () => {
    validCount() && (draft = equalColumnDraft(total(), Number(count.value), Math.round(Number(gap.value) * 1440)), renderIndividual()), validate();
  }), gap.addEventListener("input", validate), footnoteCount.addEventListener("input", validate), equal.input.addEventListener("change", () => {
    !equal.input.checked && validCount() && (draft = equalColumnDraft(total(), Number(count.value), Math.round(Number(gap.value) * 1440)), renderIndividual()), validate();
  });
  let hide = () => {
    setDialogOpen(element, false), element.replaceChildren(), host.restoreFocus();
  }, submit = () => {
    if (!source || !host.canEdit() || !validate()) return;
    let common = {
      count: Number(count.value),
      equalWidth: equal.input.checked,
      separator: separator.input.checked,
      spacingTwips: twips(Math.round(Number(gap.value) * 1440))
    };
    host.apply(
      equal.input.checked ? common : {
        ...common,
        widths: draft.widths.map((value, i) => ({
          widthTwips: twips(value),
          ...i < draft.widths.length - 1 ? { spacingTwips: twips(draft.gaps[i]) } : {}
        }))
      },
      ...source.footnoteColumns === void 0 && Number(footnoteCount.value) === 0 ? [] : [Number(footnoteCount.value)]
    ), hide();
  };
  return cancel.addEventListener("click", hide), ok.addEventListener("click", submit), onDialogDismiss(element, hide), element.addEventListener("keydown", (event) => {
    event.key === "Enter" && event.target instanceof HTMLInputElement && (event.preventDefault(), submit());
  }), {
    element,
    close: hide,
    get isOpen() {
      return isDialogOpen(element);
    },
    setLocale(next) {
      locale = next;
    },
    open() {
      source = host.section(), !(!source || !host.canEdit()) && (element.replaceChildren(...content), localizeDialog(element, locale), count.value = String(source.columns.count), footnoteCount.value = String(source.footnoteColumns ?? 0), gap.value = String((source.columns.spacingTwips ?? 720) / 1440), equal.input.checked = source.columns.equalWidth, separator.input.checked = !!source.columns.separator, draft = readColumnDraft(source, host.gutterAtTop?.()), renderIndividual(), validate(), setDialogOpen(element, true), count.focus());
    }
  };
}
var lockOf = (noDelete, noEdit) => noDelete && noEdit ? "sdtContentLocked" : noDelete ? "sdtLocked" : noEdit ? "contentLocked" : void 0;
function parseListEntries(text, existing = []) {
  return text.split(/\r\n|\r|\n/).map((line) => line.trim()).filter(Boolean).map((display) => ({
    display,
    value: existing.find((item) => item.display === display)?.value ?? display
  }));
}
function createContentControlDialog(getView) {
  let element = createDialogShell(
    "Content control properties",
    "dve-format-dialog dve-content-control-dialog"
  ), title = textInput(), tag = textInput(), noDelete = checkbox("Content control cannot be deleted"), noEdit = checkbox("Contents cannot be edited"), entries = document.createElement("textarea");
  entries.rows = 5;
  let entriesLabel = labelled("Drop-down list entries (one per line)", entries), format = textInput(), formatLabel = labelled("Date display format", format), message = document.createElement("p");
  message.setAttribute("role", "status");
  let cancel = dialogButton("Cancel"), ok = dialogButton("OK", true), content = [
    labelled("Title", title),
    labelled("Tag", tag),
    noDelete.wrapper,
    noEdit.wrapper,
    entriesLabel,
    formatLabel,
    message,
    dialogActions(cancel, ok)
  ], locale = "en", target, hide = () => {
    setDialogOpen(element, false), element.replaceChildren(), focusView(getView());
  };
  return cancel.addEventListener("click", hide), onDialogDismiss(element, hide), ok.addEventListener("click", () => {
    let view = getView(), span = view && controlAtSelection(view.state);
    if (!view?.editable || !span || !target) return hide();
    let next = { ...span.control }, set = (key, value) => {
      value ? next[key] = value : delete next[key];
    };
    set("alias", title.value), set("tag", tag.value);
    let lock = lockOf(noDelete.input.checked, noEdit.input.checked);
    lock ? next.lock = lock : delete next.lock, (next.kind === "dropDownList" || next.kind === "comboBox") && (next.items = parseListEntries(entries.value, span.control.items)), next.kind === "date" && format.value.trim() && (next.dateFormat = format.value.trim()), view.dispatch(updateControlProperties(view.state, span, next)), hide();
  }), {
    element,
    close: hide,
    setLocale(next) {
      locale = next;
    },
    get isOpen() {
      return isDialogOpen(element);
    },
    open() {
      let view = getView();
      if (!view?.editable) return;
      target = controlAtSelection(view.state)?.control, element.replaceChildren(...content), localizeDialog(element, locale), message.textContent = target ? "" : "Select a content control to edit its properties.", localizeElement(message, locale), ok.disabled = !target, title.value = target?.alias ?? "", tag.value = target?.tag ?? "", noDelete.input.checked = target?.lock === "sdtLocked" || target?.lock === "sdtContentLocked", noEdit.input.checked = target?.lock === "contentLocked" || target?.lock === "sdtContentLocked";
      let isList = target?.kind === "dropDownList" || target?.kind === "comboBox";
      entriesLabel.hidden = !isList, entries.value = (target?.items ?? []).map((item) => item.display).join(`
`), formatLabel.hidden = target?.kind !== "date", format.value = target?.dateFormat ?? "", setDialogOpen(element, true), title.focus();
    }
  };
}

// src/docx/convert-notes-dialog.ts
var CHOICES2 = [
  ["footnotesToEndnotes", "Convert all footnotes to endnotes"],
  ["endnotesToFootnotes", "Convert all endnotes to footnotes"],
  ["swap", "Swap footnotes and endnotes"]
];
function createConvertNotesDialog(host) {
  let element = createDialogShell("Convert Notes", "dve-format-dialog dve-convert-notes-dialog"), radios = /* @__PURE__ */ new Map(), options = CHOICES2.map(([value, label]) => {
    let wrapper = document.createElement("label");
    wrapper.className = "dve-dialog-check";
    let input = document.createElement("input");
    input.type = "radio", input.name = "dve-convert-notes", input.value = value, input.setAttribute("aria-label", label);
    let text = document.createElement("span");
    return text.textContent = label, wrapper.append(input, text), radios.set(value, input), wrapper;
  }), cancel = dialogButton("Cancel"), ok = dialogButton("OK", true), content = [fieldset("Convert Notes", ...options), dialogActions(cancel, ok)], locale = "en", chosen = () => [...radios].find(([, input]) => input.checked && !input.disabled)?.[0], hide = () => {
    setDialogOpen(element, false), element.replaceChildren(), host.restoreFocus();
  }, submit = () => {
    let value = chosen();
    !host.canEdit() || !value || (host.apply(value), hide());
  };
  return cancel.addEventListener("click", hide), ok.addEventListener("click", submit), onDialogDismiss(element, hide), {
    element,
    close: hide,
    setLocale(next) {
      locale = next;
    },
    get isOpen() {
      return isDialogOpen(element);
    },
    open() {
      if (!host.canEdit()) return;
      let { footnotes, endnotes } = host.counts();
      element.replaceChildren(...content), localizeDialog(element, locale), radios.get("footnotesToEndnotes").disabled = footnotes === 0, radios.get("endnotesToFootnotes").disabled = endnotes === 0, radios.get("swap").disabled = footnotes === 0 && endnotes === 0;
      for (let input of radios.values()) input.checked = false;
      let first = [...radios.values()].find((input) => !input.disabled);
      first && (first.checked = true), ok.disabled = !first, setDialogOpen(element, true), (first ?? cancel).focus();
    }
  };
}
var CAPTION_OF = {
  figure: CAPTION_LABELS[0],
  table: CAPTION_LABELS[1],
  equation: CAPTION_LABELS[2]
}, clip = (text) => text.length > 70 ? `${text.slice(0, 67)}\u2026` : text;
function referenceTargets(doc, model, kind) {
  let targets = [];
  return doc.descendants((node, pos) => {
    if (node.type.name !== "paragraph") return true;
    let text = node.textContent.trim(), bookmarks = (node.attrs.bookmarks ?? []).filter(Boolean), base = { pos, id: String(node.attrs.id), text };
    if (kind === "heading") {
      let level = headingLevel(
        { style: node.attrs.style || void 0 },
        model.paragraphStyles
      );
      level && text && targets.push({
        ...base,
        label: `${"  ".repeat(level - 1)}${clip(text)}`,
        ...bookmarks[0] ? { bookmark: bookmarks[0] } : {}
      });
    } else if (kind === "bookmark")
      for (let name of bookmarks.filter((item) => !item.startsWith("_")))
        targets.push({ ...base, label: name, bookmark: name });
    else {
      let wanted = CAPTION_OF[kind], number;
      if (node.forEach((child) => {
        seqLabelOf(child)?.toLowerCase() === wanted.toLowerCase() && (number = child.text ?? "");
      }), number !== void 0) {
        let numbered = `${text.slice(0, text.indexOf(number))}${number}`.trim();
        targets.push({
          ...base,
          label: clip(text),
          numbered,
          ...bookmarks[0] ? { bookmark: bookmarks[0] } : {}
        });
      }
    }
    return false;
  }), targets;
}
var counter = 0;
function newReferenceBookmark(existing) {
  let name;
  do
    name = `_Ref${Date.now() % 1e9 + counter++}`;
  while (existing.includes(name));
  return name;
}
function insertCrossReference(view, target, content, pageOf) {
  if (!view.editable || target.pos < 0 || target.pos >= view.state.doc.content.size || view.state.doc.nodeAt(target.pos)?.type.name !== "paragraph") return false;
  let names = bookmarkRanges(view.state.doc).map((range) => range.name), name = target.bookmark ?? newReferenceBookmark(names), tr = view.state.tr, result = content === "page" ? pageOf(target.id) ?? "1" : content === "label" ? target.numbered ?? target.text : target.text, instr = content === "page" ? ` PAGEREF ${name} \\h ` : ` REF ${name} \\h `, field = schema.text(result || name, [
    ...view.state.storedMarks ?? [],
    schema.marks.field.create({ instr, simple: true })
  ]);
  if (tr = tr.replaceSelectionWith(field, false), !names.includes(name)) {
    let at = tr.mapping.map(target.pos, 1), paragraph = tr.doc.nodeAt(at);
    paragraph?.isTextblock && (tr = setBookmark(tr, name, at + 1, at + 1 + paragraph.content.size));
  }
  return view.dispatch(closeHistory(tr).scrollIntoView()), true;
}

// src/docx/cross-reference-dialog.ts
var KINDS = [
  ["heading", "Heading"],
  ["bookmark", "Bookmark"],
  ["figure", "Figure"],
  ["table", "Table"],
  ["equation", "Equation"]
];
function contents(kind) {
  return kind === "heading" ? [
    ["text", "Heading text"],
    ["page", "Page number"]
  ] : kind === "bookmark" ? [
    ["text", "Bookmark text"],
    ["page", "Page number"]
  ] : [
    ["text", "Entire caption"],
    ["label", "Only label and number"],
    ["page", "Page number"]
  ];
}
function createCrossReferenceDialog(getView, getModel, pageOf) {
  let element = createDialogShell(
    "Cross-reference",
    "dve-format-dialog dve-cross-reference-dialog"
  ), kind = selectOf(KINDS), content = selectOf(contents("heading")), list = document.createElement("select");
  list.size = 8;
  let insert = dialogButton("Insert", true), close = dialogButton("Close"), actions = dialogActions(close, insert);
  element.append(
    labelled("Reference type", kind),
    labelled("Insert reference to", content),
    labelled("For which item", list),
    actions
  );
  let locale = "en", built = [...element.childNodes];
  element.replaceChildren();
  let targets = [], fill = () => {
    let view = getView();
    targets = view ? referenceTargets(view.state.doc, getModel(), kind.value) : [], list.replaceChildren(
      ...targets.map((target, index) => new Option(target.label, String(index)))
    ), content.replaceChildren(
      ...contents(kind.value).map(([value, label]) => new Option(label, value))
    ), localizeElement(content, locale), insert.disabled = !targets.length, targets.length && (list.selectedIndex = 0);
  }, hide = () => {
    setDialogOpen(element, false), element.replaceChildren(), focusView(getView());
  };
  return kind.addEventListener("change", fill), insert.addEventListener("click", () => {
    let view = getView(), target = targets[Number(list.value)];
    view && target && insertCrossReference(view, target, content.value, pageOf);
  }), close.addEventListener("click", hide), onDialogDismiss(element, hide), {
    element,
    open() {
      getView()?.editable && (element.replaceChildren(...built), localizeDialog(element, locale), kind.value = "heading", fill(), setDialogOpen(element, true), kind.focus());
    },
    close: hide,
    setLocale(next) {
      locale = next;
    },
    get isOpen() {
      return isDialogOpen(element);
    }
  };
}

// src/docx/drop-cap-dialog.ts
function createDropCapDialog(getView) {
  let element = createDialogShell("Drop Cap Options", "dve-format-dialog"), position = selectOf([
    ["none", "None"],
    ["drop", "Dropped"],
    ["margin", "In margin"]
  ]), font = document.createElement("input");
  font.type = "text", font.maxLength = 255;
  let lines = numberInput(1, 10, 1), distance = numberInput(0, 22, 0.01), message = document.createElement("p");
  message.setAttribute("role", "alert");
  let cancel = dialogButton("Cancel"), ok = dialogButton("OK", true), actions = dialogActions(cancel, ok), content = [
    fieldset("Position", labelled("Position", position)),
    fieldset(
      "Options",
      labelled("Font family", font),
      row(labelled("Lines to drop", lines), labelled("Distance from text (inches)", distance))
    ),
    message,
    actions
  ], locale = "en", validate = () => {
    let disabled = position.value === "none";
    for (let control of [font, lines, distance]) control.disabled = disabled;
    let valid = disabled || font.value.trim().length > 0 && lines.value !== "" && Number.isInteger(Number(lines.value)) && Number(lines.value) >= 1 && Number(lines.value) <= 10 && distance.value !== "" && Number.isFinite(Number(distance.value)) && Number(distance.value) >= 0 && Number(distance.value) <= 22;
    return message.textContent = valid ? "" : "Enter a font, 1 to 10 lines and a distance from 0 to 22 inches.", localizeElement(message, locale), ok.disabled = !valid, valid;
  };
  for (let control of [position, font, lines, distance])
    control.addEventListener("input", validate), control.addEventListener("change", validate);
  let hide = () => {
    setDialogOpen(element, false), element.replaceChildren(), focusView(getView());
  }, submit = () => {
    let view = getView();
    !view?.editable || !validate() || (setDropCap(view, position.value, {
      lines: Number(lines.value),
      distanceTwips: Math.round(Number(distance.value) * 1440),
      fontFamily: font.value.trim()
    }) || position.value === "none") && hide();
  };
  return cancel.addEventListener("click", hide), ok.addEventListener("click", submit), onDialogDismiss(element, hide), element.addEventListener("keydown", (event) => {
    event.key === "Enter" && event.target instanceof HTMLInputElement && (event.preventDefault(), submit());
  }), {
    element,
    close: hide,
    get isOpen() {
      return isDialogOpen(element);
    },
    setLocale(next) {
      locale = next;
    },
    open() {
      let view = getView();
      if (!view?.editable) return;
      let settings = readDropCap(view);
      settings && (element.replaceChildren(...content), localizeDialog(element, locale), position.value = settings.style, font.value = settings.fontFamily, lines.value = String(settings.lines), distance.value = String(settings.distanceTwips / 1440), validate(), setDialogOpen(element, true), position.focus());
    }
  };
}

// src/docx/equation-dialog.ts
function createEquationDialog(getView, reportError) {
  let element = createDialogShell("Equation", "dve-format-dialog dve-equation-dialog"), cancel = dialogButton("Cancel"), ok = dialogButton("OK", true), actions = dialogActions(cancel, ok), locale = "en", request = 0, pending = false, submit, hide = () => {
    request++, pending = false, submit = void 0, setDialogOpen(element, false), element.replaceChildren(), focusView(getView());
  };
  return ok.addEventListener("click", () => submit?.()), cancel.addEventListener("click", hide), onDialogDismiss(element, hide), {
    element,
    close: hide,
    setLocale(next) {
      locale = next;
    },
    get isOpen() {
      return pending || isDialogOpen(element);
    },
    async open() {
      let view = getView();
      if (!view?.editable) return;
      let activeRequest = ++request, selection = view.state.selection;
      pending = true;
      let loaded = await import('./equation-dialog-fields-FXFWRHQG.js').catch((cause) => {
        activeRequest === request && reportError?.(cause instanceof Error ? cause : new Error(String(cause)));
      }).finally(() => {
        activeRequest === request && (pending = false);
      });
      !loaded || activeRequest !== request || getView() !== view || !view.editable || !selection.eq(view.state.selection) || (submit = loaded.showEquationFields({
        element,
        ok,
        actions,
        locale,
        view,
        selection,
        getView,
        hide
      }));
    }
  };
}
function createFontAdvanced(mark) {
  let scale = numberInput(0, 600, 1), spacingKind = selectOf([
    ["normal", "Normal"],
    ["expanded", "Expanded"],
    ["condensed", "Condensed"]
  ]), spacingBy = numberInput(0, 1584, 0.05), positionKind = selectOf([
    ["normal", "Normal"],
    ["raised", "Raised"],
    ["lowered", "Lowered"]
  ]), positionBy = numberInput(0, 1584, 0.5), kerning = checkbox("Kerning for fonts"), kerningBy = numberInput(0.5, 1638, 0.5), ligatures = selectOf(
    LIGATURE_VALUES.map((value) => [
      value,
      value === "none" ? "None" : value === "all" ? "All" : value.replace(/([A-Z])/g, " $1").replace(/^./, (letter) => letter.toUpperCase())
    ])
  ), element = fieldset(
    "Character spacing",
    row(labelled("Scale (%)", scale)),
    row(labelled("Character spacing", spacingKind), labelled("By", spacingBy)),
    row(labelled("Position", positionKind), labelled("Position by (points)", positionBy)),
    row(kerning.wrapper, labelled("Points and above", kerningBy)),
    row(labelled("Ligatures", ligatures))
  ), note = document.createElement("p");
  note.textContent = "Review advanced formatting in Print Layout.", element.append(note);
  for (let input of [scale, spacingBy, positionBy, kerningBy]) input.required = true;
  let sync = () => {
    spacingBy.disabled = spacingKind.value === "normal" || spacingKind.selectedIndex < 0, positionBy.disabled = positionKind.value === "normal" || positionKind.selectedIndex < 0, kerningBy.disabled = !kerning.input.checked || kerning.input.indeterminate;
  };
  return scale.addEventListener("input", () => mark("scale")), ligatures.addEventListener("change", () => mark("ligatures")), spacingKind.addEventListener("change", () => {
    Number(spacingBy.value) || (spacingBy.value = "1"), sync(), mark("spacing");
  }), spacingBy.addEventListener("input", () => mark("spacing")), positionKind.addEventListener("change", () => {
    Number(positionBy.value) || (positionBy.value = "3"), sync(), mark("position");
  }), positionBy.addEventListener("input", () => mark("position")), kerning.input.addEventListener("change", () => {
    kerning.input.indeterminate = false, Number(kerningBy.value) || (kerningBy.value = "12"), sync(), mark("kerning");
  }), kerningBy.addEventListener("input", () => mark("kerning")), {
    element,
    spacingKind,
    spacingBy,
    reset(state) {
      ligatures.value = state.ligatures ?? "", state.ligatures === null && (ligatures.selectedIndex = -1), scale.value = state.scale === null ? "" : String(state.scale);
      let spacing = state.spacing ?? 0;
      spacingKind.value = spacing === 0 ? "normal" : spacing > 0 ? "expanded" : "condensed", state.spacing === null && (spacingKind.selectedIndex = -1), spacingBy.value = state.spacing === null ? "" : String(Math.abs(spacing));
      let position = state.position ?? 0;
      positionKind.value = position === 0 ? "normal" : position > 0 ? "raised" : "lowered", state.position === null && (positionKind.selectedIndex = -1), positionBy.value = state.position === null ? "" : String(Math.abs(position)), setTriState(kerning.input, state.kerning === null ? null : state.kerning > 0), kerningBy.value = state.kerning === null ? "" : String(state.kerning || 12), sync();
    },
    valid(dirty, reveal = () => {
    }) {
      for (let [key, input] of [
        ["scale", scale],
        ["spacing", spacingBy],
        ["position", positionBy],
        ["kerning", kerningBy]
      ])
        if (dirty.has(key) && !input.checkValidity())
          return reveal(), input.reportValidity(), false;
      return true;
    },
    collect(dirty) {
      let changes = {};
      return dirty.has("ligatures") && isLigatures(ligatures.value) && (changes.ligatures = ligatures.value), dirty.has("scale") && (changes.scale = Number(scale.value)), dirty.has("spacing") && (changes.spacing = spacingKind.value === "normal" ? 0 : Number(spacingBy.value) * (spacingKind.value === "condensed" ? -1 : 1)), dirty.has("position") && (changes.position = positionKind.value === "normal" ? 0 : Number(positionBy.value) * (positionKind.value === "lowered" ? -1 : 1)), dirty.has("kerning") && (changes.kerning = kerning.input.checked ? Number(kerningBy.value) : 0), changes;
    },
    previewStyle(size) {
      let factor = effectiveTextScalePercent(scale.valueAsNumber) / 100, spacing = spacingKind.value === "normal" ? 0 : Number(spacingBy.value) * (spacingKind.value === "condensed" ? -1 : 1);
      return {
        fontVariantLigatures: isLigatures(ligatures.value) ? ligatureCss(ligatures.value) : "normal",
        transform: `scaleX(${factor})`,
        letterSpacing: `${spacing / factor}pt`,
        position: "relative",
        top: `${positionKind.value === "normal" ? 0 : Number(positionBy.value) * (positionKind.value === "raised" ? -1 : 1)}pt`,
        fontKerning: kerning.input.checked && size >= Number(kerningBy.value) ? "normal" : "none"
      };
    }
  };
}

// src/docx/font-dialog-tabs.ts
function createFontDialogTabs() {
  let list = document.createElement("div");
  list.className = "dve-font-tabs", list.setAttribute("role", "tablist");
  let tabs = ["Font", "Advanced"].map((label) => dialogButton(label)), panels = tabs.map(() => document.createElement("div")), prefix = `dve-font-${Math.random().toString(36).slice(2)}`, select = (index, focus = false) => {
    tabs.forEach((tab, i) => {
      tab.setAttribute("aria-selected", String(i === index)), tab.tabIndex = i === index ? 0 : -1, panels[i].hidden = i !== index;
    }), focus && tabs[index].focus();
  };
  return tabs.forEach((tab, index) => {
    tab.id = `${prefix}-tab-${index}`, tab.setAttribute("role", "tab"), tab.setAttribute("aria-controls", `${prefix}-panel-${index}`);
    let panel = panels[index];
    panel.id = `${prefix}-panel-${index}`, panel.className = "dve-font-tab-panel", panel.setAttribute("role", "tabpanel"), panel.setAttribute("aria-labelledby", tab.id), tab.addEventListener("click", () => select(index)), tab.addEventListener("keydown", (event) => {
      ["ArrowLeft", "ArrowRight", "Home", "End"].includes(event.key) && (event.preventDefault(), select(event.key === "Home" ? 0 : event.key === "End" ? 1 : 1 - index, true));
    });
  }), list.append(...tabs), select(0), {
    list,
    basic: panels[0],
    advanced: panels[1],
    reset: () => select(0),
    showAdvanced: () => select(1)
  };
}
var UNDERLINES = [
  ["none", "(none)"],
  ["single", "Single"],
  ["double", "Double"],
  ["dotted", "Dotted"],
  ["dash", "Dashed"],
  ["wave", "Wave"]
], styleOf = (bold, italic) => bold ? italic ? "boldItalic" : "bold" : italic ? "italic" : "regular";
function createFontDialog(getView, getHistoryView = getView, getFamilies = () => {
}) {
  let element = createDialogShell("Font", "dve-format-dialog dve-font-dialog"), dirty = /* @__PURE__ */ new Set(), mark = (...fields) => {
    for (let field of fields) dirty.add(field);
    refreshPreview();
  }, advanced = createFontAdvanced(mark), tabs = createFontDialogTabs(), { input: family, list } = listInput(FONT_FAMILIES), style = selectOf([
    ["regular", "Regular"],
    ["italic", "Italic"],
    ["bold", "Bold"],
    ["boldItalic", "Bold Italic"]
  ]), size = textInput({ inputMode: "decimal" }), colorField = dialogColorField("Font color"), color = colorField.input, underline = selectOf(UNDERLINES), underlineField = dialogColorField("Underline color"), underlineColor = underlineField.input, automatic = checkbox("Automatic"), effects = {
    strike: checkbox("Strikethrough"),
    doubleStrike: checkbox("Double strikethrough"),
    superscript: checkbox("Superscript"),
    subscript: checkbox("Subscript"),
    smallCaps: checkbox("Small caps"),
    caps: checkbox("All caps"),
    hidden: checkbox("Hidden")
  }, previewBox = document.createElement("div");
  previewBox.className = "dve-format-preview";
  let preview = document.createElement("span");
  preview.textContent = "AaBbYyZz office affinity", preview.setAttribute("aria-hidden", "true"), previewBox.append(preview);
  let effectBoxes = Object.values(effects).map((item) => item.wrapper);
  tabs.basic.append(
    row(labelled("Font", family), labelled("Font style", style), labelled("Size", size)),
    row(colorField.element, labelled("Underline style", underline), underlineField.element),
    automatic.wrapper,
    fieldset("Effects", ...effectBoxes)
  ), tabs.advanced.append(advanced.element), element.append(tabs.list, tabs.basic, tabs.advanced, previewBox), element.append(list);
  let cancel = dialogButton("Cancel"), confirm = dialogButton("OK", true), actions = dialogActions(cancel, confirm);
  element.append(actions);
  let initial, refreshPreview = () => {
    let bold = style.value === "bold" || style.value === "boldItalic", italic = style.value === "italic" || style.value === "boldItalic", points = parseFontSize(size.value) ?? 11, lines = [
      underline.value !== "none" ? "underline" : "",
      effects.strike.input.checked || effects.doubleStrike.input.checked ? "line-through" : ""
    ].filter(Boolean);
    Object.assign(preview.style, {
      fontFamily: parseFontFamily(family.value) ? `"${family.value}", sans-serif` : "",
      fontSize: `${Math.min(30, Math.max(10, points * 1.3))}px`,
      fontWeight: bold ? "700" : "400",
      fontStyle: italic ? "italic" : "normal",
      color: color.value,
      textDecorationLine: lines.join(" "),
      textDecorationStyle: underline.value === "double" || effects.doubleStrike.input.checked ? "double" : underline.value === "dotted" ? "dotted" : underline.value === "dash" ? "dashed" : underline.value === "wave" ? "wavy" : "solid",
      textDecorationColor: automatic.input.checked ? "" : underlineColor.value,
      textTransform: effects.caps.input.checked ? "uppercase" : "none",
      fontVariant: effects.smallCaps.input.checked ? "small-caps" : "normal",
      verticalAlign: effects.superscript.input.checked ? "super" : effects.subscript.input.checked ? "sub" : "baseline",
      opacity: effects.hidden.input.checked ? "0.5" : "1",
      ...advanced.previewStyle(points)
    });
  };
  family.addEventListener("input", () => mark("family")), size.addEventListener("input", () => mark("size")), style.addEventListener("change", () => mark("bold", "italic")), color.addEventListener("input", () => mark("color")), underline.addEventListener("change", () => mark("underline")), underlineColor.addEventListener("input", () => {
    automatic.input.checked = false, mark("underlineColor");
  }), automatic.input.addEventListener("change", () => mark("underlineColor"));
  for (let [field, item] of Object.entries(effects))
    item.input.addEventListener("change", () => {
      item.input.indeterminate = false, item.input.checked && field === "superscript" && (effects.subscript.input.checked = false), item.input.checked && field === "subscript" && (effects.superscript.input.checked = false), mark(
        field === "superscript" || field === "subscript" ? "script" : field
      );
    });
  let collect = () => {
    let changes = {};
    if (dirty.has("family")) {
      let name = parseFontFamily(family.value);
      name && (changes.family = name);
    }
    if (dirty.has("size")) {
      let points = parseFontSize(size.value);
      points !== null && (changes.size = points);
    }
    dirty.has("color") && (changes.color = color.value, colorField.theme && (changes.colorTheme = colorField.theme)), (dirty.has("bold") || dirty.has("italic")) && (changes.bold = style.value === "bold" || style.value === "boldItalic", changes.italic = style.value === "italic" || style.value === "boldItalic"), dirty.has("underline") && (changes.underline = underline.value), dirty.has("underlineColor") && (changes.underlineColor = automatic.input.checked ? null : underlineColor.value, !automatic.input.checked && underlineField.theme && (changes.underlineColorTheme = underlineField.theme));
    for (let key of ["strike", "doubleStrike", "smallCaps", "caps", "hidden"])
      dirty.has(key) && (changes[key] = effects[key === "hidden" ? "hidden" : key].input.checked);
    return dirty.has("script") && (changes.script = effects.superscript.input.checked ? "superscript" : effects.subscript.input.checked ? "subscript" : "none"), Object.assign(changes, advanced.collect(dirty)), changes;
  }, close = () => {
    closeRibbonPopover(element), setDialogOpen(element, false), element.replaceChildren(), focusView(getView());
  }, submit = () => {
    let view = getView();
    if (advanced.valid(dirty, tabs.showAdvanced)) {
      if (view?.editable) {
        let historyView = getHistoryView() ?? view;
        historyView.dispatch(closeHistory(historyView.state.tr)), applyFontFormat(view, collect()), historyView.dispatch(closeHistory(historyView.state.tr));
      }
      close();
    }
  };
  cancel.addEventListener("click", close), confirm.addEventListener("click", submit), onDialogDismiss(element, close), element.addEventListener("keydown", (event) => {
    event.key === "Enter" && event.target instanceof HTMLInputElement && (event.preventDefault(), submit());
  });
  let content = [...element.childNodes];
  element.replaceChildren();
  let locale = "en";
  return {
    element,
    open() {
      let view = getView();
      view?.editable && (list.replaceChildren(...fontFamilyItems(getFamilies()).map((name) => new Option(name))), element.replaceChildren(...content), localizeDialog(element, locale), initial = readFontFormat(view.state), dirty.clear(), tabs.reset(), advanced.reset(initial), family.value = initial.family ?? "", size.value = initial.size === null ? "" : String(initial.size), initial.bold === null || initial.italic === null ? style.selectedIndex = -1 : style.value = styleOf(initial.bold, initial.italic), colorField.set(initial.color ?? "#000000"), initial.underline === null ? underline.selectedIndex = -1 : underline.value = initial.underline, automatic.input.checked = initial.underlineColor === null, underlineField.set(initial.underlineColor ?? "#000000"), setTriState(effects.strike.input, initial.strike), setTriState(effects.doubleStrike.input, initial.doubleStrike), setTriState(
        effects.superscript.input,
        initial.script === null ? null : initial.script === "superscript"
      ), setTriState(
        effects.subscript.input,
        initial.script === null ? null : initial.script === "subscript"
      ), setTriState(effects.smallCaps.input, initial.smallCaps), setTriState(effects.caps.input, initial.caps), setTriState(effects.hidden.input, initial.hidden), refreshPreview(), setDialogOpen(element, true), family.focus(), family.select());
    },
    close,
    setLocale(next) {
      locale = next;
    },
    get isOpen() {
      return isDialogOpen(element);
    }
  };
}
function createLineNumberDialog(host) {
  let element = createDialogShell("Line numbers", "dve-format-dialog"), enabled = checkbox("Add line numbering"), start = numberInput(1, 32767, 1), count = numberInput(1, 32767, 1), automatic = checkbox("Automatic distance from text"), distance = numberInput(0, 22, 0.01), restart = selectOf([
    ["continuous", "Continuous"],
    ["newPage", "Restart Each Page"],
    ["newSection", "Restart Each Section"]
  ]), message = document.createElement("p");
  message.setAttribute("role", "alert");
  let cancel = dialogButton("Cancel"), ok = dialogButton("OK", true), actions = dialogActions(cancel, ok), content = [
    enabled.wrapper,
    fieldset(
      "Line numbers",
      row(labelled("Start at", start), labelled("Count by", count)),
      automatic.wrapper,
      row(labelled("Distance from text (inches)", distance), labelled("Numbering", restart))
    ),
    message,
    actions
  ], locale = "en", validate = () => {
    for (let control of [start, count, automatic.input, restart])
      control.disabled = !enabled.input.checked;
    distance.disabled = !enabled.input.checked || automatic.input.checked;
    let integer = (input) => input.value !== "" && Number.isInteger(Number(input.value)) && Number(input.value) >= 1 && Number(input.value) <= 32767, valid = !enabled.input.checked || integer(start) && integer(count) && (automatic.input.checked || distance.value !== "" && Number.isFinite(Number(distance.value)) && Number(distance.value) >= 0 && Number(distance.value) <= 22);
    return message.textContent = valid ? "" : "Enter whole numbers from 1 to 32767 and a distance from 0 to 22 inches.", localizeElement(message, locale), ok.disabled = !valid, valid;
  };
  for (let control of [enabled.input, start, count, automatic.input, distance, restart])
    control.addEventListener("input", validate), control.addEventListener("change", validate);
  let hide = () => {
    setDialogOpen(element, false), element.replaceChildren(), host.restoreFocus();
  }, submit = () => {
    !host.canEdit() || !validate() || (host.apply(
      enabled.input.checked ? {
        start: Number(start.value),
        countBy: Number(count.value),
        restart: restart.value,
        ...automatic.input.checked ? {} : { distanceTwips: twips(Math.round(Number(distance.value) * 1440)) }
      } : void 0
    ), hide());
  };
  return cancel.addEventListener("click", hide), ok.addEventListener("click", submit), onDialogDismiss(element, hide), element.addEventListener("keydown", (event) => {
    event.key === "Enter" && event.target instanceof HTMLInputElement && (event.preventDefault(), submit());
  }), {
    element,
    close: hide,
    setLocale(next) {
      locale = next;
    },
    get isOpen() {
      return isDialogOpen(element);
    },
    open() {
      let section = host.section();
      if (!section || !host.canEdit()) return;
      element.replaceChildren(...content), localizeDialog(element, locale);
      let settings = section.lineNumberSettings;
      enabled.input.checked = !!settings, start.value = String(settings?.start ?? 1), count.value = String(settings?.countBy ?? 1), automatic.input.checked = settings?.distanceTwips === void 0, distance.value = String((settings?.distanceTwips ?? 360) / 1440), restart.value = settings?.restart ?? "continuous", validate(), setDialogOpen(element, true), enabled.input.focus();
    }
  };
}
var CUSTOM_PREFIX = "custom:", CUSTOM_PADDED = ["001, 002, 003, ...", "0001, 0002, 0003, ...", "00001, 00002, 00003, ..."];
function createMultilevelListDialog(getView, getModel, canEdit = () => true) {
  let element = createDialogShell("Define New Multilevel List", "dve-format-dialog"), level = selectOf(Array.from({ length: 9 }, (_, i) => [String(i), String(i + 1)])), style = selectOf([
    ["decimal", "1, 2, 3, \u2026"],
    ["decimalZero", "01, 02, 03, \u2026"],
    // MS-DOCX custom formats, which Word lists among its number styles.
    ...CUSTOM_PADDED.map(
      (format) => [`${CUSTOM_PREFIX}${format}`, format.replace("...", "\u2026")]
    ),
    ["upperRoman", "I, II, III, \u2026"],
    ["lowerRoman", "i, ii, iii, \u2026"],
    ["upperLetter", "A, B, C, \u2026"],
    ["lowerLetter", "a, b, c, \u2026"],
    ["ordinal", "1st, 2nd, 3rd, \u2026"],
    ["cardinalText", "One, Two, Three, \u2026"],
    ["ordinalText", "First, Second, Third, \u2026"],
    ["bullet", "Bullet"],
    ["none", "None"]
  ]), pattern = textInput();
  pattern.maxLength = 255;
  let start = numberInput(0, 32767, 1), restart = selectOf([]), legal = checkbox("Legal style numbering"), alignment = selectOf([
    ["left", "Left"],
    ["center", "Center"],
    ["right", "Right"]
  ]), aligned = numberInput(-22, 22, 0.01), indent = numberInput(-22, 22, 0.01), suffix = selectOf([
    ["tab", "Tab character"],
    ["space", "Space"],
    ["none", "Nothing"]
  ]), linkedStyle = selectOf([["", "(No style)"]]), tabStop = numberInput(0, 22, 0.01), markerFont = textInput(), markerSize = numberInput(1, 400, 0.5), markerColor = textInput();
  markerColor.placeholder = "#rrggbb";
  let markerBold = checkbox("Bold"), markerItalic = checkbox("Italic"), hint = document.createElement("p");
  hint.style.cssText = "font-size:12px;margin:4px 0", hint.textContent = "Use %1 through %9 for level numbers. Creates a new list for the selection.";
  let preview = document.createElement("div");
  preview.setAttribute("role", "group"), preview.setAttribute("aria-label", "List preview"), preview.style.cssText = "max-height:70px;overflow:auto;padding:8px;border:1px solid var(--dve-border,var(--office-border,#d1d5db))";
  let message = document.createElement("p");
  message.setAttribute("role", "alert");
  let ok = dialogButton("OK", true), cancel = dialogButton("Cancel"), actions = dialogActions(cancel, ok), levelField = labelled("Level to modify", level);
  levelField.style.alignContent = "start";
  let content = [
    row(levelField, preview),
    fieldset(
      "Number format",
      row(
        labelled("Number style for this level", style),
        labelled("Start at", start),
        labelled("Link level to style", linkedStyle)
      ),
      labelled("Enter formatting for number", pattern),
      hint,
      row(
        labelled("Restart list after", restart),
        legal.wrapper,
        markerBold.wrapper,
        markerItalic.wrapper
      )
    ),
    fieldset(
      "Position",
      row(
        labelled("Number alignment", alignment),
        labelled("Aligned at (inches)", aligned),
        labelled("Text indent at (inches)", indent),
        labelled("Add tab stop at (inches)", tabStop)
      ),
      row(
        labelled("Follow number with", suffix),
        labelled("Font", markerFont),
        labelled("Size (pt)", markerSize),
        labelled("Color (#rrggbb, blank for automatic)", markerColor)
      )
    ),
    message,
    actions
  ], locale = "en", drafts = [], active = 0, sourceView, valid = () => {
    let integer = (input) => input.value !== "" && Number.isInteger(Number(input.value)) && Number(input.value) >= 0 && Number(input.value) <= 32767, distance = (input) => input.value !== "" && Number.isFinite(Number(input.value)) && Math.abs(Number(input.value)) <= 22, invalidPlaceholder = [...pattern.value.matchAll(/%([1-9])/g)].some(
      (match) => Number(match[1]) > active + 1
    ), markerValid = (markerSize.value === "" || Number(markerSize.value) >= 1 && Number(markerSize.value) <= 400) && (markerColor.value.trim() === "" || /^#[0-9a-f]{6}$/i.test(markerColor.value.trim())), result = (tabStop.value === "" || Number(tabStop.value) >= 0 && Number(tabStop.value) <= 22) && integer(start) && distance(aligned) && distance(indent) && !invalidPlaceholder && markerValid;
    return message.textContent = markerValid ? result ? "" : "Enter a start from 0 to 32767, positions within 22 inches and placeholders for this level or its ancestors." : "Enter a font size from 1 to 400 and a colour such as #1F4E79.", localizeElement(message, locale), message.hidden = result, ok.disabled = !result, result;
  }, store = () => {
    if (!valid()) return false;
    let draft = drafts[active];
    style.value.startsWith(CUSTOM_PREFIX) ? (draft.numFmt = "custom", draft.numFmtFormat = style.value.slice(CUSTOM_PREFIX.length)) : (draft.numFmt = style.value, delete draft.numFmtFormat), draft.lvlText = pattern.value, draft.start = Number(start.value), draft.lvlJc = alignment.value, draft.isLgl = legal.input.checked, restart.value === "default" ? delete draft.lvlRestart : draft.lvlRestart = Number(restart.value), tabStop.value === "" ? delete draft.tabStopTwips : draft.tabStopTwips = twips(Math.round(Number(tabStop.value) * 1440)), linkedStyle.value ? (draft.paragraphStyleId = linkedStyle.value, drafts.forEach((other, index) => {
      index !== active && other.paragraphStyleId === linkedStyle.value && delete other.paragraphStyleId;
    })) : delete draft.paragraphStyleId, draft.suffix = suffix.value;
    let marker = {};
    markerFont.value.trim() && (marker.fontFamily = markerFont.value.trim()), markerSize.value !== "" && (marker.fontSizeHalfPoints = Math.round(Number(markerSize.value) * 2)), markerColor.value.trim() && (marker.color = markerColor.value.trim().toLowerCase()), markerBold.input.checked && (marker.bold = true), markerItalic.input.checked && (marker.italic = true), Object.keys(marker).length ? draft.markerFormat = marker : delete draft.markerFormat, draft.indentLeftTwips = signedTwips(Math.round(Number(indent.value) * 1440));
    let difference = Math.round((Number(indent.value) - Number(aligned.value)) * 1440);
    return delete draft.hangingTwips, delete draft.firstLineTwips, difference >= 0 ? draft.hangingTwips = twips(difference) : draft.firstLineTwips = twips(-difference), true;
  }, renderPreview = () => {
    preview.replaceChildren(
      ...drafts.map((draft, i) => {
        let line = document.createElement("div"), text = draft.numFmt === "bullet" ? draft.lvlText : draft.numFmt === "none" ? "" : draft.lvlText.replace(/%([1-9])/g, (token, digit) => {
          let ancestor = drafts[Number(digit) - 1];
          return ancestor && Number(digit) <= i + 1 ? draft.isLgl ? formatListNumber("decimal", ancestor.start) : formatListNumber(ancestor.numFmt, ancestor.start, ancestor.numFmtFormat) : token;
        });
        return line.textContent = `${text}${draft.suffix === "none" ? "" : " "}${translate(locale, "Level")} ${i + 1}`, line.style.marginLeft = `${i * 8}px`, line.style.fontWeight = i === active ? "bold" : "normal", line;
      })
    );
  }, read = () => {
    let draft = drafts[active];
    level.value = String(active);
    let numberStyle = draft.numFmt === "custom" ? `${CUSTOM_PREFIX}${draft.numFmtFormat ?? ""}` : draft.numFmt;
    [...style.options].some((option) => option.value === numberStyle) || style.append(
      new Option(
        draft.numFmt === "custom" ? draft.numFmtFormat ?? "" : numberStyle,
        numberStyle
      )
    ), style.value = numberStyle, pattern.value = draft.lvlText, start.value = String(draft.start), alignment.value = draft.lvlJc ?? "left", indent.value = String((draft.indentLeftTwips ?? 0) / 1440), aligned.value = String(
      ((draft.indentLeftTwips ?? 0) - (draft.hangingTwips ?? 0) + (draft.firstLineTwips ?? 0)) / 1440
    ), suffix.value = draft.suffix ?? "tab";
    let styles = Object.values(getModel().paragraphStyles?.styles ?? {}).sort(
      (a, b) => (a.name ?? a.id).localeCompare(b.name ?? b.id)
    );
    linkedStyle.replaceChildren(
      new Option("(No style)", ""),
      ...styles.map((item) => new Option(item.name ?? item.id, item.id))
    ), draft.paragraphStyleId && !styles.some((item) => item.id === draft.paragraphStyleId) && linkedStyle.append(new Option(draft.paragraphStyleId, draft.paragraphStyleId)), linkedStyle.value = draft.paragraphStyleId ?? "", tabStop.value = draft.tabStopTwips !== void 0 ? String(draft.tabStopTwips / 1440) : "";
    let marker = draft.markerFormat;
    markerFont.value = marker?.fontFamily ?? "", markerSize.value = marker?.fontSizeHalfPoints ? String(marker.fontSizeHalfPoints / 2) : "", markerColor.value = marker?.color ?? "", markerBold.input.checked = !!marker?.bold, markerItalic.input.checked = !!marker?.italic, legal.input.checked = !!draft.isLgl, restart.replaceChildren(
      new Option("Previous level (default)", "default"),
      new Option("Never", "0"),
      ...Array.from({ length: active }, (_, i) => new Option(`Level ${i + 1}`, String(i + 1)))
    ), restart.value = draft.lvlRestart !== void 0 && draft.lvlRestart <= active ? String(draft.lvlRestart) : "default", restart.disabled = active === 0, localizeElement(restart, locale), valid(), renderPreview();
  };
  level.addEventListener("change", () => {
    let next = Number(level.value);
    if (!store()) {
      level.value = String(active);
      return;
    }
    active = next, read();
  });
  for (let control of [
    style,
    pattern,
    start,
    restart,
    legal.input,
    alignment,
    aligned,
    indent,
    suffix,
    tabStop,
    linkedStyle,
    markerFont,
    markerSize,
    markerColor,
    markerBold.input,
    markerItalic.input
  ])
    control.addEventListener("input", () => {
      store() && renderPreview();
    });
  let hide = () => {
    setDialogOpen(element, false), element.replaceChildren(), focusView(getView());
  };
  cancel.addEventListener("click", hide);
  let submit = () => {
    let view = getView();
    !view?.editable || view !== sourceView || !canEdit() || !store() || (applyCustomList(view, getModel(), drafts), hide());
  };
  return ok.addEventListener("click", submit), onDialogDismiss(element, hide), element.addEventListener("keydown", (event) => {
    event.key === "Enter" && event.target instanceof HTMLInputElement && (event.preventDefault(), submit());
  }), {
    element,
    close: hide,
    get isOpen() {
      return isDialogOpen(element);
    },
    setLocale(next) {
      locale = next;
    },
    open() {
      let view = getView();
      if (!view?.editable || !canEdit()) return;
      sourceView = view;
      let model = getModel(), defaults = ensureListDefinition(void 0, "multilevel").catalog.abstractNums[0].levels, paragraph = view.state.selection.$from.parent;
      paragraph.type.name !== "paragraph" && view.state.doc.nodesBetween(view.state.selection.from, view.state.selection.to, (node) => {
        paragraph.type.name !== "paragraph" && node.type.name === "paragraph" && (paragraph = node);
      });
      let numbering = nodeNumbering(paragraph, model), numId = numbering?.numId;
      drafts = Array.from({ length: 9 }, (_, i) => ({
        ...model.numberingCatalog && numId ? resolveNumberingLevel(model.numberingCatalog, String(numId), i) ?? defaults[i] : defaults[i]
      })), active = Math.min(8, Math.max(0, numbering?.level ?? Number(paragraph.attrs.ilvl ?? 0))), element.replaceChildren(...content), localizeDialog(element, locale), read(), setDialogOpen(element, true), level.focus();
    }
  };
}
var WIDTHS2 = [
  ["2", "\xBC pt"],
  ["4", "\xBD pt"],
  ["6", "\xBE pt"],
  ["8", "1 pt"],
  ["12", "1\xBD pt"],
  ["18", "2\xBC pt"],
  ["24", "3 pt"],
  ["36", "4\xBD pt"],
  ["48", "6 pt"]
], SIDES = ["top", "left", "bottom", "right"], SIDE_LABELS = { top: "Top", left: "Left", bottom: "Bottom", right: "Right" }, asHex = (value) => typeof value == "string" && /^#?[0-9a-f]{6}$/i.test(value) ? `#${value.replace("#", "")}` : null;
function createPageBordersDialog(host) {
  let element = createDialogShell("Page borders", "dve-format-dialog dve-page-borders-dialog"), setting = selectOf([
    ["none", "None"],
    ["box", "Box"],
    ["custom", "Custom"]
  ]), sides2 = Object.fromEntries(
    SIDES.map((side) => [side, checkbox(SIDE_LABELS[side])])
  ), style = selectOf([
    ["single", "Single"],
    ["double", "Double"],
    ["dotted", "Dotted"],
    ["dashed", "Dashed"],
    ["thick", "Thick"]
  ]), width = selectOf(WIDTHS2), colorField = dialogColorField("Color"), color = colorField.input, automatic = checkbox("Automatic"), from = selectOf([
    ["page", "Edge of page"],
    ["text", "Text"]
  ]), distance = numberInput(0, 31, 1), display = selectOf([
    ["allPages", "All pages"],
    ["firstPage", "First page only"],
    ["notFirstPage", "All except first page"]
  ]), message = document.createElement("p");
  message.setAttribute("role", "alert");
  let cancel = dialogButton("Cancel"), ok = dialogButton("OK", true), actions = dialogActions(cancel, ok), content = [
    labelled("Setting", setting),
    fieldset("Borders", row(...SIDES.map((side) => sides2[side].wrapper))),
    row(labelled("Style", style), labelled("Width", width)),
    row(colorField.element, automatic.wrapper),
    row(
      labelled("Measure from", from),
      labelled("Distance (points)", distance),
      labelled("Show on", display)
    ),
    message,
    actions
  ], locale = "en", existing, validate = () => {
    let off = setting.value === "none";
    for (let control of [style, width, from, distance, display, automatic.input])
      control.disabled = off;
    for (let side of SIDES) sides2[side].input.disabled = setting.value !== "custom";
    colorField.disabled = off || automatic.input.checked;
    let valid = off || distance.value !== "" && Number.isInteger(Number(distance.value)) && Number(distance.value) >= 0 && Number(distance.value) <= 31 && SIDES.some((side) => sides2[side].input.checked);
    return message.textContent = valid ? "" : "Choose at least one side and a whole distance from 0 to 31 points.", localizeElement(message, locale), ok.disabled = !valid, valid;
  };
  setting.addEventListener("change", () => {
    if (setting.value === "box") for (let side of SIDES) sides2[side].input.checked = true;
    validate();
  });
  for (let control of [style, width, color, automatic.input, from, distance, display])
    for (let type of ["input", "change"]) control.addEventListener(type, validate);
  for (let side of SIDES) sides2[side].input.addEventListener("change", validate);
  let hide = () => {
    closeRibbonPopover(element), setDialogOpen(element, false), element.replaceChildren(), host.restoreFocus();
  }, submit = () => {
    if (!(!host.canEdit() || !validate())) {
      if (setting.value === "none") host.apply(void 0);
      else {
        let pen = {
          style: style.value,
          sizeEighthPoints: Number(width.value),
          spacePoints: Number(distance.value),
          ...automatic.input.checked ? {} : { color: color.value.toUpperCase(), ...borderThemeFields(colorField.theme) }
        }, borders = {
          ...Object.fromEntries(
            SIDES.filter((side) => sides2[side].input.checked).map((side) => {
              let shadow = existing?.[side]?.shadow;
              return [side, shadow === void 0 ? pen : { ...pen, shadow }];
            })
          ),
          offsetFrom: from.value,
          ...display.value !== "allPages" ? { display: display.value } : {},
          ...existing?.zOrder ? { zOrder: existing.zOrder } : {}
        };
        host.apply(borders);
      }
      hide();
    }
  };
  return cancel.addEventListener("click", hide), ok.addEventListener("click", submit), onDialogDismiss(element, hide), element.addEventListener("keydown", (event) => {
    event.key === "Enter" && event.target instanceof HTMLInputElement && (event.preventDefault(), submit());
  }), {
    element,
    close: hide,
    setLocale(next) {
      locale = next;
    },
    get isOpen() {
      return isDialogOpen(element);
    },
    open() {
      let section = host.section();
      if (!section || !host.canEdit()) return;
      existing = section.pageBorders, element.replaceChildren(...content), localizeDialog(element, locale);
      let present = SIDES.filter((side) => existing?.[side]);
      setting.value = present.length ? present.length === 4 ? "box" : "custom" : "none";
      for (let side of SIDES) sides2[side].input.checked = !!existing?.[side];
      let pen = existing?.top ?? existing?.left ?? existing?.bottom ?? existing?.right, known = ["single", "double", "dotted", "dashed", "thick"];
      style.value = known.includes(pen?.style ?? "") ? pen.style : "single", width.value = WIDTHS2.some(([value]) => value === String(pen?.sizeEighthPoints)) ? String(pen?.sizeEighthPoints) : "4", automatic.input.checked = !asHex(pen?.color), colorField.set(
        asHex(pen?.color) ?? "#000000",
        asHex(pen?.color) ? borderThemeReference(pen) : void 0
      ), from.value = existing?.offsetFrom ?? "page", distance.value = String(pen?.spacePoints ?? 24), display.value = existing?.display ?? "allPages", validate(), setDialogOpen(element, true), setting.focus();
    }
  };
}
var MESSAGES2 = {
  range: "Enter measurements from 0 to 22 inches (a page must be larger than 0).",
  width: "The margins leave less than 0.5 inch of text width. Reduce the left, right or gutter margin.",
  height: "The margins leave less than 0.5 inch of text height. Reduce the top or bottom margin."
};
function createPageSetupDialog(host) {
  let element = createDialogShell("Page setup", "dve-format-dialog dve-page-setup-dialog"), inch = () => numberInput(0, 22, 0.05), top = inch(), bottom = inch(), left = inch(), right = inch(), gutter = inch(), header = inch(), footer = inch(), orientation = selectOf([
    ["portrait", "Portrait"],
    ["landscape", "Landscape"]
  ]), size = selectOf([...PAGE_SIZE_OPTIONS, ["custom", "Custom size"]]), width = numberInput(0.1, 22, 0.05), height = numberInput(0.1, 22, 0.05), message = document.createElement("p");
  message.className = "dve-dialog-message", message.setAttribute("role", "alert");
  let cancel = dialogButton("Cancel"), confirm = dialogButton("OK", true), actions = dialogActions(cancel, confirm);
  element.append(
    fieldset(
      "Margins",
      row(labelled("Top", top), labelled("Bottom", bottom)),
      row(labelled("Left", left), labelled("Right", right)),
      row(labelled("Gutter", gutter))
    ),
    fieldset(
      "Header",
      row(labelled("Header from edge", header), labelled("Footer from edge", footer))
    ),
    fieldset(
      "Paper size",
      row(labelled("Orientation", orientation), labelled("Paper size", size)),
      row(labelled("Width", width), labelled("Height", height))
    ),
    message,
    actions
  );
  let locale = "en", content = [...element.childNodes];
  element.replaceChildren();
  let values = () => ({
    topIn: top.valueAsNumber,
    bottomIn: bottom.valueAsNumber,
    leftIn: left.valueAsNumber,
    rightIn: right.valueAsNumber,
    gutterIn: gutter.valueAsNumber,
    headerIn: header.valueAsNumber,
    footerIn: footer.valueAsNumber,
    orientation: orientation.value === "landscape" ? "landscape" : "portrait",
    widthIn: width.valueAsNumber,
    heightIn: height.valueAsNumber
  }), say = (problem) => {
    message.textContent = problem ? MESSAGES2[problem] : "", localizeElement(message, locale);
  }, validate = () => {
    let problem = validatePageSetup(values());
    say(problem), confirm.disabled = !!problem;
  };
  size.addEventListener("change", () => {
    let preset = PAGE_SIZES[size.value];
    preset && (width.value = String(Math.round(preset[0] / 1440 * 1e3) / 1e3), height.value = String(Math.round(preset[1] / 1440 * 1e3) / 1e3)), validate();
  });
  let syncPreset = () => {
    let hasPaperSize = [width, height].every(
      (input) => Number.isFinite(input.valueAsNumber) && !input.validity.rangeUnderflow && !input.validity.rangeOverflow
    );
    size.value = (hasPaperSize ? presetOf(values()) : null) ?? "custom", validate();
  };
  width.addEventListener("input", syncPreset), height.addEventListener("input", syncPreset);
  for (let input of [top, bottom, left, right, gutter, header, footer])
    input.addEventListener("input", validate);
  orientation.addEventListener("change", validate);
  let hide = () => {
    setDialogOpen(element, false), element.replaceChildren(), host.restoreFocus();
  }, submit = () => {
    let settings = values();
    validatePageSetup(settings) || (host.apply(settings), hide());
  };
  return cancel.addEventListener("click", hide), confirm.addEventListener("click", submit), onDialogDismiss(element, hide), element.addEventListener("keydown", (event) => {
    event.key === "Enter" && event.target instanceof HTMLInputElement && (event.preventDefault(), submit());
  }), {
    element,
    open() {
      let section = host.section();
      if (!section || !host.canEdit()) return;
      let current = readPageSetup(section);
      element.replaceChildren(...content), localizeDialog(element, locale), top.value = String(current.topIn), bottom.value = String(current.bottomIn), left.value = String(current.leftIn), right.value = String(current.rightIn), gutter.value = String(current.gutterIn), header.value = String(current.headerIn), footer.value = String(current.footerIn), orientation.value = current.orientation, width.value = String(current.widthIn), height.value = String(current.heightIn), syncPreset(), setDialogOpen(element, true), top.focus(), top.select();
    },
    close: hide,
    setLocale(next) {
      locale = next;
    },
    get isOpen() {
      return isDialogOpen(element);
    }
  };
}

// src/docx/paragraph-dialog.ts
function createParagraphDialog(getView, getModel) {
  let element = createDialogShell("Paragraph", "dve-format-dialog dve-paragraph-dialog"), align = selectOf([
    ["left", "Left"],
    ["center", "Centered"],
    ["right", "Right"],
    ["justify", "Justified"]
  ]), left = numberInput(0, 22, 0.05), right = numberInput(0, 22, 0.05), special = selectOf([
    ["none", "(none)"],
    ["firstLine", "First line"],
    ["hanging", "Hanging"]
  ]), by = numberInput(0, 22, 0.05), before = numberInput(0, 1584, 1), after = numberInput(0, 1584, 1), lineRule = selectOf([
    ["single", "Single spacing"],
    ["oneAndHalf", "One and a half"],
    ["double", "Double spacing"],
    ["atLeast", "At least"],
    ["exactly", "Exactly"],
    ["multiple", "Multiple"]
  ]), lineAt = numberInput(0.1, 132, 0.05), contextual = checkbox("Do not add space between paragraphs of the same style"), pagination = {
    widowControl: checkbox("Widow/Orphan control"),
    keepNext: checkbox("Keep with next"),
    keepLines: checkbox("Keep lines together"),
    pageBreakBefore: checkbox("Page break before"),
    suppressLineNumbers: checkbox("Suppress line numbers")
  }, toggles = [
    ["contextualSpacing", contextual],
    ["widowControl", pagination.widowControl],
    ["keepNext", pagination.keepNext],
    ["keepLines", pagination.keepLines],
    ["pageBreakBefore", pagination.pageBreakBefore],
    ["suppressLineNumbers", pagination.suppressLineNumbers]
  ], cancel = dialogButton("Cancel"), confirm = dialogButton("OK", true), actions = dialogActions(cancel, confirm);
  element.append(
    fieldset("General", labelled("Alignment", align)),
    fieldset(
      "Indentation",
      row(labelled("Left", left), labelled("Right", right)),
      row(labelled("Special", special), labelled("By", by))
    ),
    fieldset(
      "Spacing",
      row(labelled("Before", before), labelled("After", after)),
      row(labelled("Line spacing", lineRule), labelled("At", lineAt)),
      contextual.wrapper
    ),
    fieldset("Pagination", ...Object.values(pagination).map((item) => item.wrapper)),
    actions
  );
  let dirty = /* @__PURE__ */ new Set(), mark = (...fields) => {
    for (let field of fields) dirty.add(field);
  }, syncEnabled = () => {
    by.disabled = special.value === "none", lineAt.disabled = ["single", "oneAndHalf", "double"].includes(lineRule.value);
  };
  align.addEventListener("change", () => mark("align")), left.addEventListener("input", () => mark("leftInches")), right.addEventListener("input", () => mark("rightInches")), special.addEventListener("change", () => {
    special.value !== "none" && !Number(by.value) && (by.value = "0.5"), mark("special", "specialInches"), syncEnabled();
  }), by.addEventListener("input", () => mark("specialInches", "special")), before.addEventListener("input", () => mark("beforePt")), after.addEventListener("input", () => mark("afterPt")), lineRule.addEventListener("change", () => {
    (!lineAt.value || lineAt.disabled) && (lineAt.value = lineRule.value === "multiple" ? "1.1" : "12"), mark("lineRule", "lineAt"), syncEnabled();
  }), lineAt.addEventListener("input", () => mark("lineAt", "lineRule"));
  for (let [field, item] of toggles)
    item.input.addEventListener("change", () => {
      item.input.indeterminate = false, mark(field);
    });
  let number = (input) => {
    let value = Number(input.value);
    return input.value !== "" && Number.isFinite(value) ? value : void 0;
  }, collect = () => {
    let out = {};
    dirty.has("align") && (out.align = align.value), dirty.has("leftInches") && (out.leftInches = number(left)), dirty.has("rightInches") && (out.rightInches = number(right)), (dirty.has("special") || dirty.has("specialInches")) && (out.special = special.value, out.specialInches = special.value === "none" ? 0 : number(by) ?? 0.5), dirty.has("beforePt") && (out.beforePt = number(before)), dirty.has("afterPt") && (out.afterPt = number(after)), (dirty.has("lineRule") || dirty.has("lineAt")) && (out.lineRule = lineRule.value, out.lineAt = number(lineAt));
    for (let [field, item] of toggles) dirty.has(field) && (out[field] = item.input.checked);
    for (let key of Object.keys(out))
      out[key] === void 0 && delete out[key];
    return out;
  }, close = () => {
    setDialogOpen(element, false), element.replaceChildren(), focusView(getView());
  }, submit = () => {
    let view = getView();
    view && applyParagraphFormat(view, collect()), close();
  };
  cancel.addEventListener("click", close), confirm.addEventListener("click", submit), onDialogDismiss(element, close), element.addEventListener("keydown", (event) => {
    event.key === "Enter" && event.target instanceof HTMLInputElement && (event.preventDefault(), submit());
  });
  let show = (input, value) => {
    input.value = value === null ? "" : String(Math.round(value * 100) / 100);
  }, content = [...element.childNodes];
  element.replaceChildren();
  let locale = "en";
  return {
    element,
    open() {
      let view = getView();
      if (!view?.editable) return;
      element.replaceChildren(...content), localizeDialog(element, locale);
      let format = readParagraphFormat(view.state, getModel());
      dirty.clear(), format.align === null ? align.selectedIndex = -1 : align.value = format.align, show(left, format.leftInches), show(right, format.rightInches), format.special === null ? special.selectedIndex = -1 : special.value = format.special, show(by, format.special === "none" ? null : format.specialInches), show(before, format.beforePt), show(after, format.afterPt), format.lineRule === null ? lineRule.selectedIndex = -1 : lineRule.value = format.lineRule, show(
        lineAt,
        ["single", "oneAndHalf", "double"].includes(String(format.lineRule)) ? null : format.lineAt
      );
      for (let [field, item] of toggles) setTriState(item.input, format[field]);
      syncEnabled(), setDialogOpen(element, true), align.focus();
    },
    close,
    setLocale(next) {
      locale = next;
    },
    get isOpen() {
      return isDialogOpen(element);
    }
  };
}

// src/docx/paste-special-dialog.ts
function pasteSpecialFormats(contents2) {
  return [
    ...contents2.html ? [{ option: "source", label: "HTML Format" }] : [],
    ...contents2.rtf?.html ? [{ option: "rtf", label: "Formatted Text (RTF)" }] : [],
    ...contents2.text ? [{ option: "text", label: "Unformatted Text" }] : []
  ];
}
function createPasteSpecialDialog(viewOf) {
  let element = createDialogShell("Paste Special", "dve-format-dialog dve-paste-special"), formats = document.createElement("select");
  formats.size = 3;
  let note = document.createElement("p");
  note.className = "dve-paste-special-note";
  let cancel = dialogButton("Cancel"), ok = dialogButton("OK", true), locale = "en", contents2 = null, currentTarget, opening = 0, hide = () => {
    opening++, currentTarget = void 0, contents2 = null, setDialogOpen(element, false), element.replaceChildren(), viewOf()?.focus();
  }, submit = () => {
    let view = currentTarget?.(), option = formats.value;
    if (!view || !contents2 || !formats.value) return hide();
    let payload = option === "rtf" ? contents2.rtf : { html: contents2.html, text: contents2.text ?? "" };
    hide(), payload && pastePayload(view, payload, option === "rtf" ? "source" : option);
  }, show = (message) => {
    let content = message ? [note, dialogActions(ok)] : [labelled("Paste as:", formats), dialogActions(cancel, ok)];
    element.replaceChildren(...content), localizeDialog(element, locale), note.textContent = message ? translate(locale, message) : "", setDialogOpen(element, true), (message ? ok : formats).focus();
  };
  return cancel.addEventListener("click", hide), ok.addEventListener("click", () => contents2 && formats.value ? submit() : hide()), formats.addEventListener("dblclick", submit), formats.addEventListener("keydown", (event) => {
    event.key === "Enter" && (event.preventDefault(), submit());
  }), onDialogDismiss(element, hide), {
    element,
    close: hide,
    setLocale(next) {
      locale = next;
    },
    get isOpen() {
      return isDialogOpen(element);
    },
    open() {
      let view = viewOf();
      if (!view?.editable) return;
      let { doc, selection } = view.state;
      currentTarget = () => viewOf() === view && !view.isDestroyed && view.editable && view.state.doc === doc && selection.eq(view.state.selection) ? view : void 0;
      let attempt = ++opening;
      contents2 = null, readClipboardContents().then((read) => read ? { read } : { denied: true }).catch(() => ({ denied: true })).then((result) => {
        if (attempt !== opening || !currentTarget?.()) return;
        if ("denied" in result) {
          show(
            "The browser did not let the editor read the clipboard. Press Ctrl+V to paste instead."
          );
          return;
        }
        let offered = pasteSpecialFormats(result.read);
        if (!offered.length) {
          show("The clipboard holds nothing the editor can paste.");
          return;
        }
        contents2 = result.read, formats.replaceChildren(
          ...offered.map(({ option, label }) => new Option(translate(locale, label), option))
        ), formats.selectedIndex = 0, show(null);
      });
    }
  };
}
function createReviewOptionsDialog(getView) {
  let element = createDialogShell("Tracking options", "dve-format-dialog"), controls = {
    trackFormatting: checkbox("Track formatting"),
    trackMoves: checkbox("Track moves")
  }, dirty = /* @__PURE__ */ new Set(), cancel = dialogButton("Cancel"), ok = dialogButton("OK", true), locale = "en", close = () => {
    setDialogOpen(element, false), element.replaceChildren(), focusView(getView());
  }, content = [
    fieldset("Tracking", controls.trackFormatting.wrapper, controls.trackMoves.wrapper),
    dialogActions(cancel, ok)
  ];
  for (let name of ["trackFormatting", "trackMoves"])
    controls[name].input.addEventListener("change", () => dirty.add(name));
  return cancel.addEventListener("click", close), onDialogDismiss(element, close), ok.addEventListener("click", () => {
    let view = getView();
    if (!view?.editable) return;
    let preferences = Object.fromEntries(
      [...dirty].map((name) => [name, controls[name].input.checked])
    );
    setReviewRecordingPreferences(preferences)(view.state, view.dispatch, view) && close();
  }), {
    element,
    get isOpen() {
      return isDialogOpen(element);
    },
    open() {
      let view = getView();
      if (view?.editable) {
        dirty.clear();
        for (let name of ["trackFormatting", "trackMoves"])
          controls[name].input.checked = view.state.doc.attrs[name] !== false;
        element.append(...content), localizeDialog(element, locale), setDialogOpen(element, true);
      }
    },
    close,
    setLocale(value) {
      locale = value, localizeDialog(element, locale);
    }
  };
}

// src/docx/shape-text-dialog.ts
function createShapeTextDialog(getView) {
  let element = createDialogShell("Add Text", "dve-format-dialog dve-shape-text-dialog"), text = document.createElement("textarea");
  text.rows = 5;
  let message = document.createElement("p");
  message.setAttribute("role", "status");
  let cancel = dialogButton("Cancel"), ok = dialogButton("OK", true), content = [labelled("Text", text), message, dialogActions(cancel, ok)], locale = "en", hide = () => {
    setDialogOpen(element, false), element.replaceChildren(), focusView(getView());
  };
  return cancel.addEventListener("click", hide), onDialogDismiss(element, hide), ok.addEventListener("click", () => {
    let view = getView();
    view && setShapeText(view, text.value.split(/\r\n|\r|\n/)), hide();
  }), {
    element,
    close: hide,
    setLocale(next) {
      locale = next;
    },
    get isOpen() {
      return isDialogOpen(element);
    },
    open() {
      let view = getView(), shape = view && selectedShape(view.state);
      if (!view?.editable) return;
      element.replaceChildren(...content), localizeDialog(element, locale);
      let target = shape?.member ? shape.member.member.shape : shape?.spec, editable = !!(shape?.member ? target : target?.textEditable);
      text.value = target?.text?.join(`
`) ?? "", text.disabled = !editable, ok.disabled = !editable, message.textContent = shape ? editable ? "" : "This shape has formatted text that the editor cannot change." : "Select a shape first.", localizeElement(message, locale), setDialogOpen(element, true), text.focus();
    }
  };
}

// src/docx/split-cells-dialog.ts
function createSplitCellsDialog(viewOf) {
  let element = createDialogShell("Split cells", "dve-format-dialog"), columns = numberInput(1, 63, 1), rows = numberInput(1, 63, 1), note = document.createElement("p");
  note.textContent = "Split the cell into this many columns and rows.";
  let error = document.createElement("p");
  error.setAttribute("role", "alert"), error.hidden = true;
  let cancel = dialogButton("Cancel"), ok = dialogButton("OK", true), content = [
    fieldset(
      "Split cells",
      row(labelled("Number of columns", columns), labelled("Number of rows", rows))
    ),
    note,
    error,
    dialogActions(cancel, ok)
  ], locale = "en", valid = () => [columns, rows].every(
    (input) => input.checkValidity() && Number.isInteger(input.valueAsNumber)
  ), dimensions = () => ({ rows: rows.valueAsNumber, columns: columns.valueAsNumber }), validate = () => {
    let view = viewOf(), sizeValid = valid(), supported = view && sizeValid && canExecuteTableCommand(view, "splitCell", dimensions());
    error.hidden = !sizeValid || !!supported, ok.disabled = !supported, error.hidden ? ok.removeAttribute("aria-description") : ok.setAttribute("aria-description", error.textContent ?? "");
  }, hide = () => {
    setDialogOpen(element, false), element.replaceChildren(), viewOf()?.focus();
  }, submit = () => {
    let view = viewOf();
    !view || !valid() || (executeTableCommand(view, "splitCell", dimensions()) ? hide() : validate());
  };
  return columns.addEventListener("input", validate), rows.addEventListener("input", validate), cancel.addEventListener("click", hide), ok.addEventListener("click", submit), onDialogDismiss(element, hide), element.addEventListener("keydown", (event) => {
    event.key === "Enter" && event.target instanceof HTMLInputElement && (event.preventDefault(), submit());
  }), {
    element,
    close: hide,
    setLocale(next) {
      locale = next;
    },
    get isOpen() {
      return isDialogOpen(element);
    },
    open() {
      let view = viewOf(), target = view && splitTarget(view);
      !view?.editable || !target || (element.replaceChildren(...content), localizeDialog(element, locale), error.textContent = translate(locale, "tableTab.splitDimensions"), columns.value = String(target.columns), rows.value = String(target.rows), validate(), setDialogOpen(element, true), columns.focus());
    }
  };
}

// src/docx/table-cell-alignment-dialog.ts
function createCellAlignmentField() {
  let control = selectOf([
    ["", "Mixed"],
    ["default", "Default alignment"],
    ["top", "Top"],
    ["center", "Center"],
    ["bottom", "Bottom"],
    ["both", "Justified (imported)"]
  ]), mixed = control.options[0];
  mixed.disabled = true;
  let justified = control.options[control.options.length - 1];
  justified.disabled = true;
  let changed = false;
  return control.addEventListener("change", () => {
    changed = true;
  }), {
    element: fieldset("Cell alignment", labelled("Cell vertical alignment", control)),
    load(context) {
      changed = false;
      let values = context.cells.map((cell) => cell.verticalAlign ?? "default");
      control.value = values.every((value) => value === values[0]) ? values[0] : "", mixed.hidden = control.value !== "", justified.hidden = control.value !== "both";
    },
    patch() {
      if (changed)
        return control.value === "default" ? null : control.value;
    }
  };
}
var sides = ["top", "bottom", "left", "right"];
function createCellMarginFields(onChange) {
  let defaults = checkbox("Use table defaults"), controls = Object.fromEntries(
    sides.map((side) => [side, numberInput(0, 22, 5e-3)])
  ), changed = /* @__PURE__ */ new Set(), reset = false, element = fieldset(
    "Selected cell margins (inches)",
    defaults.wrapper,
    row(labelled("Cell top", controls.top), labelled("Cell bottom", controls.bottom)),
    row(labelled("Cell left", controls.left), labelled("Cell right", controls.right))
  ), syncDisabled = () => {
    for (let control of Object.values(controls)) control.disabled = defaults.input.checked;
  };
  defaults.input.addEventListener("change", () => {
    reset = defaults.input.checked, reset && changed.clear(), syncDisabled(), onChange();
  });
  for (let side of sides)
    controls[side].addEventListener("input", () => {
      changed.add(side), reset = false, defaults.input.checked = defaults.input.indeterminate = false, syncDisabled(), onChange();
    });
  return {
    element,
    load(context) {
      changed.clear(), reset = false;
      let inherits = context.cells.map((cell) => !Object.keys(cell.margins).length);
      setTriState(
        defaults.input,
        inherits.every((value) => value === inherits[0]) ? inherits[0] : null
      );
      for (let side of sides) {
        let values = context.cells.map(
          (cell) => cell.margins[side] ?? context.margins[side] ?? context.inheritedMargins[side] ?? 0
        );
        controls[side].value = values.every((value) => value === values[0]) ? String(values[0] / 1440) : "";
      }
      syncDisabled();
    },
    valid() {
      return reset || [...changed].every((side) => {
        let value = Number(controls[side].value);
        return controls[side].value !== "" && Number.isFinite(value) && value >= 0 && value <= 22;
      });
    },
    patch() {
      if (reset) return null;
      if (changed.size)
        return Object.fromEntries(
          [...changed].map((side) => [
            side,
            signedTwips(Math.round(Number(controls[side].value) * 1440))
          ])
        );
    }
  };
}

// src/docx/table-properties-dialog.ts
function createTablePropertiesDialog(viewOf) {
  let element = createDialogShell("Table properties", "dve-format-dialog"), alignment = selectOf([
    ["left", "Left"],
    ["center", "Center"],
    ["right", "Right"]
  ]), indent = numberInput(-22, 22, 0.01), specified = checkbox("Specify height"), height = numberInput(0.01, 22, 0.01), rule = selectOf([
    ["atLeast", "At least"],
    ["exact", "Exactly"]
  ]), split = checkbox("Allow row to break across pages"), header = checkbox("Repeat as header row at the top of each page"), sides2 = ["top", "bottom", "left", "right"], margins = Object.fromEntries(
    sides2.map((side) => [side, numberInput(0, 22, 5e-3)])
  ), note = document.createElement("p");
  note.textContent = "Row settings apply to selected rows. Cell margins apply to selected cells; untouched overrides are kept.";
  let message = document.createElement("p");
  message.id = "dve-table-properties-measurement-error", message.setAttribute("role", "alert");
  let cancel = dialogButton("Cancel"), ok = dialogButton("OK", true), actions = dialogActions(cancel, ok), cellMargins = createCellMarginFields(() => validate()), cellAlignment = createCellAlignmentField(), content = [
    fieldset(
      "Table",
      row(labelled("Table alignment", alignment), labelled("Indent from left (inches)", indent))
    ),
    fieldset(
      "Row",
      specified.wrapper,
      row(labelled("Height (inches)", height), labelled("Row height is", rule)),
      split.wrapper,
      header.wrapper
    ),
    fieldset(
      "Default cell margins (inches)",
      row(labelled("Top", margins.top), labelled("Bottom", margins.bottom)),
      row(labelled("Left", margins.left), labelled("Right", margins.right))
    ),
    cellMargins.element,
    cellAlignment.element,
    note,
    message,
    actions
  ], locale = "en", changed = /* @__PURE__ */ new Set(), controls = {
    alignment,
    indent,
    specified: specified.input,
    height,
    rule,
    split: split.input,
    header: header.input,
    ...margins
  }, validate = () => {
    height.disabled = rule.disabled = !specified.input.checked, indent.disabled = alignment.value !== "left";
    let invalid = Object.entries(controls).filter(
      ([key, control]) => (changed.has(key) || key === "height" && changed.has("specified")) && control instanceof HTMLInputElement && control.type === "number" && !control.disabled && (!Number.isFinite(control.valueAsNumber) || control.valueAsNumber < Number(control.min) || control.valueAsNumber > Number(control.max))
    );
    return invalid.some(([, control]) => control === height) ? (height.setAttribute("aria-invalid", "true"), height.setAttribute("aria-describedby", message.id)) : (height.removeAttribute("aria-invalid"), height.removeAttribute("aria-describedby")), ok.disabled = invalid.length > 0 || !cellMargins.valid(), message.textContent = ok.disabled ? "Enter a measurement within the displayed range." : "", localizeElement(message, locale), !ok.disabled;
  };
  for (let [key, control] of Object.entries(controls))
    control.addEventListener("input", () => {
      changed.add(key), validate();
    }), control.addEventListener("change", () => {
      changed.add(key), validate();
    });
  let opener, hide = (restoreToOpener = true) => {
    setDialogOpen(element, false), element.replaceChildren(), (!restoreToOpener || !opener?.isConnected) && focusView(viewOf()), opener = void 0;
  }, submit = () => {
    let view = viewOf();
    if (!view || !validate()) return;
    let patch = {};
    (changed.has("specified") || changed.has("height") || changed.has("rule")) && (specified.input.checked ? ((changed.has("specified") || changed.has("height")) && (patch.heightTwips = twips(Math.round(Number(height.value) * 1440))), rule.value && (changed.has("rule") || changed.has("specified")) && (patch.heightRule = rule.value === "exact" ? "exact" : "atLeast")) : (patch.heightTwips = void 0, patch.heightRule = void 0)), changed.has("split") && (patch.cantSplit = !split.input.checked), changed.has("header") && (patch.header = header.input.checked);
    let marginPatch = {};
    for (let side of sides2)
      changed.has(side) && (marginPatch[side] = signedTwips(Math.round(Number(margins[side].value) * 1440)));
    let selected = alignment.value, horizontal = changed.has("alignment") && (selected === "left" || selected === "center" || selected === "right") ? selected : void 0;
    applyTableProperties(view, patch, marginPatch, cellMargins.patch(), cellAlignment.patch(), {
      ...horizontal !== void 0 && { alignment: horizontal },
      ...!indent.disabled && changed.has("indent") && {
        indentTwips: signedTwips(Math.round(Number(indent.value) * 1440))
      }
    }) && hide(false);
  };
  return cancel.addEventListener("click", () => hide()), ok.addEventListener("click", submit), onDialogDismiss(element, hide), element.addEventListener("keydown", (event) => {
    event.key === "Enter" && event.target instanceof HTMLInputElement && (event.preventDefault(), submit());
  }), {
    element,
    close: hide,
    setLocale(next) {
      locale = next;
    },
    get isOpen() {
      return isDialogOpen(element);
    },
    open(trigger) {
      let view = viewOf(), context = view && tablePropertiesContext(view.state);
      if (!view?.editable || !context) return;
      changed.clear(), element.replaceChildren(...content), localizeDialog(element, locale), alignment.value = context.table.attrs.alignment ?? context.table.attrs.styleAlignment ?? "left";
      let indentTwips = context.table.attrs.indentTwips ?? context.table.attrs.styleIndentTwips;
      indent.value = String(typeof indentTwips == "number" ? indentTwips / 1440 : 0);
      let common = (read) => {
        let values = context.rows.map((row2) => read(row2.properties));
        return values.every((value) => value === values[0]) ? values[0] : null;
      };
      setTriState(
        specified.input,
        common((p) => p.heightTwips != null)
      );
      let heightTwips = common((p) => p.heightTwips ?? null);
      height.value = heightTwips == null ? "" : String(heightTwips / 1440), rule.value = common((p) => p.heightRule ?? "atLeast") ?? "", setTriState(
        split.input,
        common((p) => !p.cantSplit)
      ), setTriState(
        header.input,
        common((p) => !!p.header)
      );
      for (let side of sides2)
        margins[side].value = String(
          (context.margins[side] ?? context.inheritedMargins[side] ?? 0) / 1440
        );
      cellMargins.load(context), cellAlignment.load(context), validate(), opener = trigger, opener?.focus(), setDialogOpen(element, true), specified.input.focus();
    }
  };
}

// src/docx/text-box-dialog.ts
var DEFAULT = { lines: [], widthPx: 192, heightPx: 96, border: true }, inches = (px) => String(Math.round(px / 96 * 100) / 100);
function createTextBoxDialog(getView) {
  let element = createDialogShell("Text box", "dve-format-dialog dve-text-box-dialog"), text = document.createElement("textarea");
  text.rows = 5;
  let width = numberInput(0.25, 22, 0.01), height = numberInput(0.25, 22, 0.01), border = checkbox("Outline"), message = document.createElement("p");
  message.setAttribute("role", "alert");
  let cancel = dialogButton("Cancel"), ok = dialogButton("OK", true), actions = dialogActions(cancel, ok), content = [
    labelled("Text", text),
    row(labelled("Width (inches)", width), labelled("Height (inches)", height), border.wrapper),
    message,
    actions
  ], locale = "en", editing, inRange = (input) => input.value !== "" && Number(input.value) >= 0.25 && Number(input.value) <= 22, validate = () => {
    let valid = inRange(width) && inRange(height);
    return message.textContent = valid ? "" : "Enter a width and height from 0.25 to 22 inches.", localizeElement(message, locale), ok.disabled = !valid, valid;
  };
  for (let control of [width, height]) control.addEventListener("input", validate);
  let hide = () => {
    setDialogOpen(element, false), element.replaceChildren(), focusView(getView());
  }, submit = () => {
    let view = getView();
    if (!view?.editable || !validate()) return;
    let settings = {
      lines: text.value.split(/\r\n|\r|\n/),
      widthPx: Math.round(Number(width.value) * 96),
      heightPx: Math.round(Number(height.value) * 96),
      border: border.input.checked
    };
    editing !== void 0 ? updateTextBox(view, editing, settings) : insertTextBox(view, settings), hide();
  };
  return cancel.addEventListener("click", hide), ok.addEventListener("click", submit), onDialogDismiss(element, hide), {
    element,
    close: hide,
    setLocale(next) {
      locale = next;
    },
    get isOpen() {
      return isDialogOpen(element);
    },
    open() {
      let view = getView();
      if (!view?.editable) return;
      let selected = selectedTextBox(view.state);
      editing = selected?.pos;
      let settings = selected?.settings ?? DEFAULT;
      element.replaceChildren(...content), localizeDialog(element, locale), text.value = settings.lines.join(`
`), width.value = inches(settings.widthPx), height.value = inches(settings.heightPx), border.input.checked = settings.border, validate(), setDialogOpen(element, true), text.focus();
    }
  };
}

// src/docx/zoom-dialog.ts
var CHOICES3 = [
  ["200", "200%"],
  ["100", "100%"],
  ["75", "75%"],
  ["width", "Page width"],
  ["page", "Whole page"],
  ["pages", "Two pages"],
  ["custom", "Percent:"]
];
function parseZoomPercent(text) {
  let value = Number(text.trim().replace(/%$/, ""));
  return text.trim() && Number.isFinite(value) ? Math.max(10, Math.min(500, Math.round(value))) : null;
}
function createZoomDialog(host) {
  let element = createDialogShell("Zoom", "dve-format-dialog dve-zoom-dialog"), radios = /* @__PURE__ */ new Map(), options = CHOICES3.map(([value, label]) => {
    let wrapper = document.createElement("label");
    wrapper.className = "dve-dialog-check";
    let input = document.createElement("input");
    input.type = "radio", input.name = "dve-zoom", input.value = value, input.setAttribute("aria-label", label);
    let text = document.createElement("span");
    return text.textContent = label, wrapper.append(input, text), radios.set(value, input), wrapper;
  }), percent = numberInput(10, 500, 1), preview = document.createElement("p");
  preview.className = "dve-zoom-preview", preview.textContent = "AaBbYyZz";
  let cancel = dialogButton("Cancel"), confirm = dialogButton("OK", true), actions = dialogActions(cancel, confirm);
  element.append(
    fieldset("Zoom to", ...options, labelled("Percent", percent)),
    fieldset("Preview", preview),
    actions
  );
  let locale = "en", content = [...element.childNodes];
  element.replaceChildren();
  let chosen = () => [...radios].find(([, input]) => input.checked)?.[0] ?? "custom", showPreview = () => {
    let value = chosen(), size = value === "width" || value === "page" || value === "pages" ? host.fitPercent(value) : value === "custom" ? parseZoomPercent(percent.value) : Number(value);
    preview.style.fontSize = `${Math.round((size ?? 100) / 100 * 14)}px`;
  }, session, cleanup = () => {
    setDialogOpen(element, false), element.replaceChildren(), host.restoreFocus();
  }, hide = () => session?.close(), submit = () => {
    let value = chosen();
    if (value === "width" || value === "page" || value === "pages") host.fit(value);
    else {
      let next = value === "custom" ? parseZoomPercent(percent.value) : Number(value);
      if (next === null) {
        percent.focus();
        return;
      }
      host.setPercent(next);
    }
    return true;
  };
  for (let input of radios.values()) input.addEventListener("change", showPreview);
  return percent.addEventListener("input", () => {
    let radio2 = radios.get("custom");
    radio2 && (radio2.checked = true), showPreview();
  }), {
    element,
    open() {
      session?.dispose(), element.replaceChildren(...content), localizeDialog(element, locale);
      let current = host.percent(), preset = ["200", "100", "75"].find((value) => Number(value) === current);
      percent.value = String(current);
      let radio2 = radios.get(preset ?? "custom");
      radio2 && (radio2.checked = true), showPreview(), session = createDialogSession({
        element,
        confirm,
        cancel,
        submit,
        finish: cleanup,
        enter: (event) => event.target?.tagName === "INPUT"
      }), setDialogOpen(element, true), (radio2 ?? percent).focus();
    },
    close: hide,
    setLocale(next) {
      locale = next;
    },
    get isOpen() {
      return isDialogOpen(element);
    }
  };
}

export { createBookmarkDialog, createBordersDialog, createCaptionDialog, createCellsDialog, createColumnsDialog, createContentControlDialog, createConvertNotesDialog, createCrossReferenceDialog, createDropCapDialog, createEquationDialog, createFontDialog, createLineNumberDialog, createMultilevelListDialog, createPageBordersDialog, createPageSetupDialog, createParagraphDialog, createPasteSpecialDialog, createReviewOptionsDialog, createShapeTextDialog, createSplitCellsDialog, createTablePropertiesDialog, createTextBoxDialog, createZoomDialog };
