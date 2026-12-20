import { ViewerDialog } from './chunk-VVRYIKTU.js';

// src/visio/stencil-master-dialog.ts
var nextField = 0, hex = (color) => color && /^#[0-9a-f]{6}$/i.test(color) ? color.toLowerCase() : "#000000", round = (value, places = 3) => String(Number(value.toFixed(places)));
function pickShape(pane, root, t) {
  let choices = [root];
  for (let shape of choices)
    for (let child of shape.children)
      (child.kind === "shape" || child.kind === "group") && choices.push(child);
  if (choices.length === 1) return Promise.resolve(root);
  let doc = pane.ownerDocument;
  return new Promise((resolve) => {
    let ok = t("OK"), select = doc.createElement("select");
    for (let item of choices) {
      let option = doc.createElement("option");
      option.value = item.id, option.textContent = [
        item.name || item.nameU,
        "#" + item.id,
        item.text.plainText.slice(0, 64)
      ].filter(Boolean).join(" \xB7 "), select.append(option);
    }
    let dialog = new ViewerDialog(
      pane,
      "stencil-dialog",
      t("Edit Master"),
      [ok, t("Cancel")],
      (button) => {
        resolve(button === ok ? choices[select.selectedIndex] : void 0), dialog.close();
      }
    ), label = doc.createElement("label");
    label.append(t("Shape to edit"), select), dialog.body.append(label), dialog.dialog.setAttribute("close-label", t("Close")), dialog.dialog.addEventListener(
      "office-dialog-close",
      () => {
        resolve(void 0), queueMicrotask(() => dialog.dialog.remove());
      },
      { once: true }
    ), dialog.show();
  });
}
async function askMasterEdit(pane, root, t, note) {
  let shape = await pickShape(pane, root, t);
  if (!shape) return;
  let format = await askMasterFormat(pane, shape, t, note, shape !== root);
  if (format && Object.keys(format).length) return { shapeId: shape.id, format };
}
function askMasterFormat(pane, shape, t, note, member = false) {
  let doc = pane.ownerDocument;
  return new Promise((resolve) => {
    let ok = t("OK"), form = doc.createElement("form"), field = (label, input) => {
      let wrapper = doc.createElement("label");
      return wrapper.textContent = t(label), input.id = `stencil-master-field-${++nextField}`, wrapper.append(input), form.append(wrapper), input;
    }, text = field("Default shape text", doc.createElement("textarea"));
    text.maxLength = 4096, text.value = shape.text.plainText;
    let number = (label, value, step, min) => {
      let input = field(label, doc.createElement("input"));
      return input.type = "number", input.step = step, input.min = min, input.value = round(value), input.validity.stepMismatch && (input.step = "any"), input;
    }, color = (label, value) => {
      let input = field(label, doc.createElement("input"));
      return input.type = "color", input.value = hex(value), input;
    }, width = number("Width (in)", shape.width, "0.01", "0.01"), height = number("Height (in)", shape.height, "0.01", "0.01");
    if (member) {
      width.disabled = height.disabled = true;
      let hint = doc.createElement("p");
      hint.textContent = t("Resize the group as a whole."), form.append(hint);
    }
    let fill = color("Fill colour", shape.style.fill), line = color("Line colour", shape.style.lineColor), weight = number("Line weight (pt)", shape.style.lineWidth * 72, "0.25", "0"), size = number("Font size (pt)", shape.text.fontSize * 72, "0.5", "1"), fontColor = color("Text colour", shape.text.color), flags = ["Bold", "Italic", "Underline"].map((label) => {
      let wrapper = doc.createElement("label"), input = doc.createElement("input");
      return input.type = "checkbox", input.checked = !!shape.text[label.toLowerCase()], wrapper.append(input, ` ${t(label)}`), form.append(wrapper), input;
    }), align = field("Text alignment", doc.createElement("select"));
    for (let [value, label] of [
      ["", "Unchanged"],
      ["left", "Left"],
      ["center", "Center"],
      ["right", "Right"],
      ["justify", "Justify"]
    ]) {
      let option = doc.createElement("option");
      option.value = value, option.textContent = t(label), align.append(option);
    }
    if (note) {
      let paragraph = doc.createElement("p");
      paragraph.textContent = t(note), form.append(paragraph);
    }
    let initial = {
      fill: fill.value,
      line: line.value,
      fontColor: fontColor.value,
      flags: flags.map((input) => input.checked)
    };
    form.addEventListener("submit", (event) => {
      event.preventDefault();
      let format = {};
      text.value !== shape.text.plainText && (format.text = text.value);
      let changedNumber = (input, before) => {
        if (input.disabled || !input.value) return;
        let value = Number(input.value);
        return input.value !== round(before) && Number.isFinite(value) ? value : void 0;
      }, w = changedNumber(width, shape.width), h = changedNumber(height, shape.height), lw = changedNumber(weight, shape.style.lineWidth * 72), fs = changedNumber(size, shape.text.fontSize * 72);
      w !== void 0 && (format.width = w), h !== void 0 && (format.height = h), lw !== void 0 && (format.lineWeight = lw), fs !== void 0 && (format.fontSize = fs), fill.value !== initial.fill && (format.fillColor = fill.value), line.value !== initial.line && (format.lineColor = line.value), fontColor.value !== initial.fontColor && (format.fontColor = fontColor.value), ["bold", "italic", "underline"].forEach((key, index) => {
        flags[index].checked !== initial.flags[index] && (format[key] = flags[index].checked);
      }), align.value && (format.horizontalAlign = align.value), resolve(format), dialog.close();
    });
    let dialog = new ViewerDialog(
      pane,
      "stencil-dialog",
      t("Edit Master"),
      [ok, t("Cancel")],
      (button) => {
        button === ok ? form.requestSubmit() : dialog.close();
      }
    );
    dialog.body.append(form), dialog.dialog.setAttribute("close-label", t("Close")), dialog.dialog.addEventListener(
      "office-dialog-close",
      () => {
        resolve(void 0), queueMicrotask(() => dialog.dialog.remove());
      },
      { once: true }
    ), dialog.show();
  });
}

export { askMasterEdit, askMasterFormat };
