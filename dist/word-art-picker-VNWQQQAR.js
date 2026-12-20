import { defineDialogFooter } from './chunk-4INH5I6K.js';
import { defineDialog } from './chunk-DHWAV7LQ.js';
import './chunk-CNLG6MPB.js';
import './chunk-LC3J4FK3.js';
import './chunk-5M7LW5LN.js';
import './chunk-BLDJNF5J.js';
import './chunk-RC3W3CDI.js';
import './chunk-O2P4IQXC.js';
import { wordArtTransforms, WORD_ART_STYLES, wordArtPaintEquals, wordArtCssShadow, renderWordArtSvg } from 'ooxml-core/drawingml';
import { normalizeLocale } from 'ooxml-core/i18n';

// raw-css:src/form/word-art-picker.css?raw
var word_art_picker_default = `.office-word-art {
	display: grid;
	gap: 12px;
}

.office-word-art input,
.office-word-art select {
	padding: 6px 8px;
	font: inherit;
	color: inherit;
	background: var(--office-surface);
	border: 1px solid var(--office-border);
	border-radius: 4px;
}

.office-word-art-choices {
	display: grid;
	grid-template-columns: repeat(auto-fit, minmax(49px, 1fr));
	gap: 6px;
	max-height: 181px;
	overflow: auto;
}

.office-word-art-choices button {
	padding: 6px 8px;
	font:
		bold 26px Arial,
		sans-serif;
	border: 1px solid var(--office-border);
	border-radius: 4px;
	background: var(--office-surface);
	cursor: pointer;
}

.office-word-art label {
	display: grid;
	gap: 4px;
}

.office-word-art-preview {
	display: grid;
	place-items: center;
	min-height: 80px;
}

.office-word-art-preview svg {
	max-width: 100%;
}

.office-word-art-choices button[aria-pressed='true'] {
	border-color: var(--office-accent);
	background: var(--office-accent-soft);
}

@media (forced-colors: active) {
	.office-word-art-choices button[aria-pressed='true'] {
		border-color: Highlight;
		outline: 2px solid Highlight;
		outline-offset: -2px;
	}
}
`;
var LOCALES = ["en", "fr", "de", "es", "zh-CN"], labels = {
  textNoShape: [
    "No Transform",
    "Aucune transformation",
    "Keine Transformation",
    "Sin transformaci\xF3n",
    "\u65E0\u8F6C\u6362"
  ],
  textArchUp: ["Arch Up", "Arc vers le haut", "Bogen aufw\xE4rts", "Arco hacia arriba", "\u4E0A\u5F27\u5F62"],
  textArchDown: ["Arch Down", "Arc vers le bas", "Bogen abw\xE4rts", "Arco hacia abajo", "\u4E0B\u5F27\u5F62"],
  textCircle: ["Circle", "Cercle", "Kreis", "C\xEDrculo", "\u5706\u5F62"],
  textWave1: ["Wave 1", "Vague 1", "Welle 1", "Onda 1", "\u6CE2\u6D6A 1"],
  textInflate: ["Inflate", "Gonfler", "Aufbl\xE4hen", "Inflar", "\u81A8\u80C0"],
  textDeflate: ["Deflate", "D\xE9gonfler", "Abflachen", "Desinflar", "\u6536\u7F29"],
  textCurveUp: [
    "Curve Up",
    "Courbe vers le haut",
    "Kurve aufw\xE4rts",
    "Curva hacia arriba",
    "\u4E0A\u66F2\u7EBF"
  ],
  textCurveDown: [
    "Curve Down",
    "Courbe vers le bas",
    "Kurve abw\xE4rts",
    "Curva hacia abajo",
    "\u4E0B\u66F2\u7EBF"
  ],
  textWave2: ["Wave 2", "Vague 2", "Welle 2", "Onda 2", "\u6CE2\u6D6A 2"],
  textWave4: ["Wave 4", "Vague 4", "Welle 4", "Onda 4", "\u6CE2\u6D6A 4"],
  textDoubleWave1: ["Double Wave", "Double vague", "Doppelwelle", "Onda doble", "\u53CC\u6CE2\u6D6A"],
  textCanUp: [
    "Can Up",
    "Cylindre vers le haut",
    "Zylinder aufw\xE4rts",
    "Cilindro hacia arriba",
    "\u4E0A\u7F50\u5F62"
  ],
  textCanDown: [
    "Can Down",
    "Cylindre vers le bas",
    "Zylinder abw\xE4rts",
    "Cilindro hacia abajo",
    "\u4E0B\u7F50\u5F62"
  ],
  textButton: ["Button", "Bouton", "Schaltfl\xE4che", "Bot\xF3n", "\u6309\u94AE"],
  textRingInside: ["Ring Inside", "Anneau int\xE9rieur", "Ring innen", "Anillo interior", "\u5185\u73AF"],
  textRingOutside: ["Ring Outside", "Anneau ext\xE9rieur", "Ring au\xDFen", "Anillo exterior", "\u5916\u73AF"],
  textCascadeUp: [
    "Cascade Up",
    "Cascade vers le haut",
    "Kaskade aufw\xE4rts",
    "Cascada hacia arriba",
    "\u4E0A\u5C42\u53E0"
  ],
  textCascadeDown: [
    "Cascade Down",
    "Cascade vers le bas",
    "Kaskade abw\xE4rts",
    "Cascada hacia abajo",
    "\u4E0B\u5C42\u53E0"
  ],
  textTriangle: ["Triangle", "Triangle", "Dreieck", "Tri\xE1ngulo", "\u4E09\u89D2\u5F62"],
  textTriangleInverted: [
    "Triangle Inverted",
    "Triangle invers\xE9",
    "Dreieck umgekehrt",
    "Tri\xE1ngulo invertido",
    "\u5012\u4E09\u89D2\u5F62"
  ],
  textStop: ["Stop", "Arr\xEAt", "Stopp", "Parada", "\u505C\u6B62"],
  textChevron: ["Chevron", "Chevron", "Winkel", "Chevron", "V \u5F62"],
  textChevronInverted: [
    "Chevron Inverted",
    "Chevron invers\xE9",
    "Winkel umgekehrt",
    "Chevron invertido",
    "\u5012 V \u5F62"
  ],
  textInflateBottom: [
    "Inflate Bottom",
    "Gonfler en bas",
    "Unten aufbl\xE4hen",
    "Inflar abajo",
    "\u4E0B\u90E8\u81A8\u80C0"
  ],
  textInflateTop: ["Inflate Top", "Gonfler en haut", "Oben aufbl\xE4hen", "Inflar arriba", "\u4E0A\u90E8\u81A8\u80C0"],
  textDeflateBottom: [
    "Deflate Bottom",
    "D\xE9gonfler en bas",
    "Unten abflachen",
    "Desinflar abajo",
    "\u4E0B\u90E8\u6536\u7F29"
  ],
  textDeflateTop: [
    "Deflate Top",
    "D\xE9gonfler en haut",
    "Oben abflachen",
    "Desinflar arriba",
    "\u4E0A\u90E8\u6536\u7F29"
  ],
  textSlantUp: [
    "Slant Up",
    "Inclinaison vers le haut",
    "Schr\xE4g aufw\xE4rts",
    "Inclinar hacia arriba",
    "\u4E0A\u503E\u659C"
  ],
  textSlantDown: [
    "Slant Down",
    "Inclinaison vers le bas",
    "Schr\xE4g abw\xE4rts",
    "Inclinar hacia abajo",
    "\u4E0B\u503E\u659C"
  ],
  textFadeRight: [
    "Fade Right",
    "Fondu vers la droite",
    "Nach rechts verblassen",
    "Desvanecer a la derecha",
    "\u53F3\u6E10\u9690"
  ],
  textFadeLeft: [
    "Fade Left",
    "Fondu vers la gauche",
    "Nach links verblassen",
    "Desvanecer a la izquierda",
    "\u5DE6\u6E10\u9690"
  ],
  textFadeUp: [
    "Fade Up",
    "Fondu vers le haut",
    "Nach oben verblassen",
    "Desvanecer hacia arriba",
    "\u4E0A\u6E10\u9690"
  ],
  textFadeDown: [
    "Fade Down",
    "Fondu vers le bas",
    "Nach unten verblassen",
    "Desvanecer hacia abajo",
    "\u4E0B\u6E10\u9690"
  ],
  textArchUpPour: [
    "Arch Up Pour",
    "Arc vers le haut vers\xE9",
    "Bogen aufw\xE4rts gie\xDFen",
    "Arco hacia arriba vertido",
    "\u4E0A\u5F27\u5F62\u503E\u6CFB"
  ],
  textArchDownPour: [
    "Arch Down Pour",
    "Arc vers le bas vers\xE9",
    "Bogen abw\xE4rts gie\xDFen",
    "Arco hacia abajo vertido",
    "\u4E0B\u5F27\u5F62\u503E\u6CFB"
  ],
  textCirclePour: ["Circle Pour", "Cercle vers\xE9", "Kreis gie\xDFen", "C\xEDrculo vertido", "\u5706\u5F62\u503E\u6CFB"],
  textButtonPour: [
    "Button Pour",
    "Bouton vers\xE9",
    "Schaltfl\xE4che gie\xDFen",
    "Bot\xF3n vertido",
    "\u6309\u94AE\u503E\u6CFB"
  ],
  textDeflateInflate: [
    "Deflate Inflate",
    "D\xE9gonfler et gonfler",
    "Abflachen und aufbl\xE4hen",
    "Desinflar e inflar",
    "\u7F29\u5C0F\u5E76\u81A8\u80C0"
  ],
  textDeflateInflateDeflate: [
    "Deflate Inflate Deflate",
    "D\xE9gonfler, gonfler, d\xE9gonfler",
    "Abflachen, aufbl\xE4hen, abflachen",
    "Desinflar, inflar y desinflar",
    "\u7F29\u5C0F\u3001\u81A8\u80C0\u3001\u7F29\u5C0F"
  ],
  textPlain: ["Plain", "Simple", "Einfach", "Simple", "\u666E\u901A"]
};
function wordArtTransformLabel(preset, locale) {
  let index = LOCALES.indexOf(normalizeLocale(locale, LOCALES, "en"));
  return labels[preset]?.[index] ?? preset;
}

// src/form/word-art-picker.ts
var previewId = 0;
function pickWordArt(host, labels2, initial) {
  let doc = host.ownerDocument, registry = doc.defaultView?.customElements;
  defineDialog(registry), defineDialogFooter(registry);
  let dialog = doc.createElement("office-ui-dialog");
  dialog.heading = labels2.heading, dialog.closeLabel = labels2.close;
  let style = doc.createElement("style");
  style.textContent = word_art_picker_default;
  let body = doc.createElement("div");
  body.className = "office-word-art";
  let input = doc.createElement("input");
  input.type = "text", input.setAttribute("aria-label", labels2.text), input.value = initial?.text ?? labels2.placeholder, input.addEventListener("focus", () => input.select(), { once: true });
  let choices = doc.createElement("div");
  choices.className = "office-word-art-choices";
  let transformLabel = doc.createElement("label");
  transformLabel.textContent = labels2.transform;
  let transform = doc.createElement("select"), initialPreset = initial?.style.warp?.preset ?? "textNoShape";
  for (let preset of /* @__PURE__ */ new Set([...wordArtTransforms(), initialPreset])) {
    let option = doc.createElement("option");
    option.value = preset, option.textContent = wordArtTransformLabel(preset, labels2.locale), transform.append(option);
  }
  transform.value = initialPreset, transformLabel.append(transform);
  let preview = doc.createElement("div");
  preview.className = "office-word-art-preview", preview.setAttribute("role", "img"), preview.setAttribute("aria-label", labels2.preview);
  let id = `office-word-art-preview-${++previewId}`, footer = doc.createElement("office-ui-dialog-footer");
  return footer.slot = "footer", body.append(input, choices, transformLabel, preview), dialog.append(style, body, footer), new Promise((resolve) => {
    let variants = [...WORD_ART_STYLES], initialStyle = initial?.style, selected = initial ? variants.findIndex((item) => wordArtPaintEquals(item, initial.style)) : 0;
    initial && selected < 0 && (selected = variants.push(initial.style) - 1);
    let value = () => {
      let text = input.value.trim(), chosen = variants[selected];
      if (!chosen || !text) return;
      let { warp: _previousWarp, ...paint } = chosen, preset = transform.value, warp = preset === "textNoShape" ? void 0 : initialStyle?.warp?.preset === preset ? initialStyle.warp : { preset, guides: [] };
      return { text, style: { ...paint, ...warp ? { warp } : {} } };
    }, submit = () => {
      let current = value();
      current && (resolve(current), dialog.close());
    }, sync = () => {
      let current = value();
      preview.innerHTML = current ? renderWordArtSvg({
        id,
        style: current.style,
        lines: [current.text],
        width: 344,
        height: 80,
        fontPx: 32
      }) : "";
      for (let [index, choice] of Array.from(choices.querySelectorAll("button")).entries())
        choice.setAttribute("aria-pressed", String(index === selected)), choice.tabIndex = index === selected ? 0 : -1;
      footer.state = {
        actions: [
          { id: "cancel", label: labels2.cancel },
          {
            id: "confirm",
            label: labels2.confirm,
            variant: "primary",
            disabled: !input.value.trim()
          }
        ]
      };
    };
    variants.forEach((variant, index) => {
      let button = doc.createElement("button");
      button.type = "button", button.setAttribute("aria-label", labels2.style(index + 1)), button.textContent = "Aa", button.style.color = `#${variant.fill}`, variant.gradient && (button.style.backgroundImage = `linear-gradient(${variant.gradient.angle / 6e4 + 90}deg, #${variant.fill}, #${variant.gradient.end})`, button.style.backgroundClip = "text", button.style.webkitTextFillColor = "transparent"), variant.outline && (button.style.webkitTextStroke = `1px #${variant.outline}`), button.style.textShadow = wordArtCssShadow(variant, 0.7) ?? "", button.addEventListener("click", () => {
        selected = index, sync();
      }), choices.append(button);
    }), input.addEventListener("input", sync), transform.addEventListener("change", sync), choices.addEventListener("keydown", (event) => {
      let columns = doc.defaultView?.getComputedStyle(choices).gridTemplateColumns.split(" ").length ?? 1, delta = { ArrowLeft: -1, ArrowRight: 1, ArrowUp: -columns, ArrowDown: columns }, offset = Object.entries(delta).find(([key]) => key === event.key)?.[1];
      offset === void 0 && event.key !== "Home" && event.key !== "End" || (event.preventDefault(), selected = event.key === "Home" ? 0 : event.key === "End" ? variants.length - 1 : Math.max(0, Math.min(variants.length - 1, selected + (offset ?? 0))), sync(), choices.querySelectorAll("button")[selected]?.focus());
    }), input.addEventListener("keydown", (event) => {
      event.key === "Enter" && !event.isComposing && (event.preventDefault(), submit());
    }), footer.addEventListener("office-dialog-footer-request", (event) => {
      event.detail.id === "confirm" ? submit() : dialog.close();
    }), dialog.addEventListener("office-dialog-close", () => {
      resolve(void 0), queueMicrotask(() => dialog.remove());
    }), sync(), host.append(dialog), dialog.show();
  });
}

export { pickWordArt };
