import { isPictureWatermark } from './chunk-JHMMITZQ.js';
import './chunk-PHLBU5RE.js';
import { createDialogShell, dialogActions, onDialogDismiss, localizeDialog, setDialogOpen, isDialogOpen } from './chunk-3KBFP3ZH.js';
import { selectOf, dialogButton, checkbox, listInput, textInput, labelled, row } from './chunk-YWXTCBDD.js';
import { localizeElement } from './chunk-Z7YCQDRB.js';
import './chunk-H5AT22L4.js';
import './chunk-XDXV6CB6.js';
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
import { PICTURE_WATERMARK_SCALES, pictureWatermarkSizePt } from 'ooxml-core/docx';

var PRESETS = ["CONFIDENTIAL", "DRAFT", "DO NOT COPY", "SAMPLE", "URGENT"], DEFAULT_COLOR = "#c0c0c0", DEFAULT_AREA = { widthPt: 468, heightPt: 648 };
function createWatermarkDialog(host) {
  let element = createDialogShell("Printed watermark", "dve-format-dialog dve-watermark-dialog"), setting = selectOf([
    ["none", "No watermark"],
    ["picture", "Picture watermark"],
    ["text", "Text watermark"]
  ]), choose = dialogButton("Select Picture\u2026"), fileInput = document.createElement("input");
  fileInput.type = "file", fileInput.accept = "image/png,image/jpeg,image/gif,image/bmp", fileInput.hidden = true;
  let pictureName = document.createElement("span");
  pictureName.className = "dve-watermark-picture-name";
  let scale = selectOf([
    ["auto", "Auto"],
    ...PICTURE_WATERMARK_SCALES.map((value) => [String(value), `${value}%`])
  ]), washout = checkbox("Washout"), { input: text, list } = listInput(PRESETS), font = textInput(), color = document.createElement("input");
  color.type = "color";
  let layout = selectOf([
    ["diagonal", "Diagonal"],
    ["horizontal", "Horizontal"]
  ]), semi = checkbox("Semitransparent"), message = document.createElement("p");
  message.setAttribute("role", "alert");
  let cancel = dialogButton("Cancel"), ok = dialogButton("OK", true), actions = dialogActions(cancel, ok), content = [
    labelled("Setting", setting),
    row(choose, pictureName),
    fileInput,
    row(labelled("Scale", scale), washout.wrapper),
    labelled("Text", text),
    list,
    row(labelled("Font", font), labelled("Color", color)),
    row(labelled("Layout", layout), semi.wrapper),
    message,
    actions
  ], locale = "en", picture, initial, validate = () => {
    let mode = setting.value;
    for (let control of [text, font, color, layout, semi.input])
      control.disabled = mode !== "text";
    for (let control of [choose, scale, washout.input]) control.disabled = mode !== "picture";
    let valid = mode === "none" || (mode === "text" ? text.value.trim() !== "" : !!picture);
    return message.textContent = valid ? "" : mode === "text" ? "Enter the watermark text." : "Select a picture for the watermark.", localizeElement(message, locale), ok.disabled = !valid, valid;
  };
  for (let control of [setting, text, font, color, layout, semi.input, scale, washout.input])
    for (let type of ["input", "change"]) control.addEventListener(type, validate);
  choose.addEventListener("click", () => fileInput.click()), fileInput.addEventListener("change", async () => {
    let file = fileInput.files?.[0];
    if (fileInput.value = "", !(!file || !host.stagePicture)) {
      try {
        picture = { ...await host.stagePicture(file), natural: !0 }, pictureName.textContent = file.name;
      } catch (cause) {
        host.reportError?.(cause);
      }
      validate();
    }
  });
  let hide = () => {
    setDialogOpen(element, false), element.replaceChildren(), host.restoreFocus();
  }, pictureSpec = async () => {
    if (!picture) return;
    let chosen = scale.value === "auto" ? "auto" : Number(scale.value), unchanged = initial && picture.partName === initial.partName && (initial.scale ?? "auto") === chosen && !picture.natural, size = { widthPt: picture.widthPt, heightPt: picture.heightPt };
    if (!unchanged) {
      let natural = picture.natural ? size : await host.pictureSize?.(picture.partName, picture.contentType) ?? size;
      size = pictureWatermarkSizePt(natural, chosen, host.textArea?.() ?? DEFAULT_AREA);
    }
    return {
      kind: "picture",
      partName: picture.partName,
      contentType: picture.contentType,
      ...size,
      scale: chosen,
      washout: washout.input.checked,
      ...picture.title ? { title: picture.title } : {}
    };
  }, submit = async () => {
    if (!host.canEdit() || !validate()) return;
    let mode = setting.value, spec = mode === "picture" ? await pictureSpec() : mode === "text" ? {
      text: text.value.trim(),
      color: color.value.toLowerCase(),
      semitransparent: semi.input.checked,
      layout: layout.value,
      ...font.value.trim() ? { fontFamily: font.value.trim() } : {}
    } : void 0;
    host.apply(spec), hide();
  };
  return cancel.addEventListener("click", hide), ok.addEventListener("click", () => {
    submit();
  }), onDialogDismiss(element, hide), element.addEventListener("keydown", (event) => {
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
      if (!host.canEdit()) return;
      let current = host.current(), textSpec = current && !isPictureWatermark(current) ? current : void 0;
      initial = isPictureWatermark(current) ? current : void 0, picture = initial && { ...initial }, element.replaceChildren(...content), localizeDialog(element, locale), setting.value = initial ? "picture" : textSpec ? "text" : "none", pictureName.textContent = initial?.title ?? "", scale.value = typeof initial?.scale == "number" ? String(initial.scale) : "auto", washout.input.checked = initial?.washout ?? true, text.value = textSpec?.text ?? "", font.value = textSpec?.fontFamily ?? "Calibri", color.value = textSpec?.color ?? DEFAULT_COLOR, layout.value = textSpec?.layout ?? "diagonal", semi.input.checked = textSpec?.semitransparent ?? true, validate(), setDialogOpen(element, true), setting.focus();
    }
  };
}

export { createWatermarkDialog };
