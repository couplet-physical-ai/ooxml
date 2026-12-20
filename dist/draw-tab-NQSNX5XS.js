import { injectDrawStyles } from './chunk-XH4QLZOM.js';
export { setDrawHelpers } from './chunk-XH4QLZOM.js';
import './chunk-N4ZGDTWZ.js';
import { loadTools } from './chunk-J2753JH6.js';
import { DrawState, inkPensLabels } from './chunk-4XHYNS4M.js';
import './chunk-LBNASNNP.js';
import { refitRibbon, GROUP_ICONS } from './chunk-6IHET2RT.js';
import { group, tool } from './chunk-MYBHPSZO.js';
import './chunk-BIMWSURU.js';
import { closeRibbonPopover, mountPopover } from './chunk-YT74G3VA.js';
import { ribbonIconPaths, ribbonIcon } from './chunk-AIVGOBMC.js';
import { emit } from './chunk-KGFONXPF.js';
import { translate, localizeElement, localeOf } from './chunk-Z7YCQDRB.js';
import { strings } from './chunk-H5AT22L4.js';
import './chunk-XDXV6CB6.js';
import './chunk-IQYJ42MR.js';
import { registerInkElements } from './chunk-2EHTBTAG.js';
import { inkMathRecognizer } from './chunk-GPGCR2NA.js';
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

// src/docx/locales/draw.ts
var entries = [
  ["Draw", "Dessin", "Zeichnen", "Dibujar", "\u7ED8\u56FE"],
  ["Drawing Tools", "Outils de dessin", "Zeichentools", "Herramientas de dibujo", "\u7ED8\u56FE\u5DE5\u5177"],
  ["Touch", "Tactile", "Toucheingabe", "T\xE1ctil", "\u89E6\u6478"],
  ["Convert", "Convertir", "Konvertieren", "Convertir", "\u8F6C\u6362"],
  ["Replay", "Relecture", "Wiedergabe", "Reproducci\xF3n", "\u91CD\u64AD"],
  ["Lasso Select", "S\xE9lection par lasso", "Lassoauswahl", "Selecci\xF3n de lazo", "\u5957\u7D22\u9009\u62E9"],
  ["Thickness", "\xC9paisseur", "St\xE4rke", "Grosor", "\u7C97\u7EC6"],
  ["Add Pen", "Ajouter un stylet", "Stift hinzuf\xFCgen", "Agregar l\xE1piz", "\u6DFB\u52A0\u7B14"],
  ["Pen", "Stylet", "Stift", "L\xE1piz", "\u7B14"],
  ["Pencil", "Crayon", "Bleistift", "L\xE1piz de grafito", "\u94C5\u7B14"],
  ["Highlighter", "Surligneur", "Textmarker", "Marcador de resaltado", "\u8367\u5149\u7B14"],
  ["Action Pen", "Stylet d\u2019action", "Aktionsstift", "L\xE1piz de acci\xF3n", "\u64CD\u4F5C\u7B14"],
  ["Pens", "Stylets", "Stifte", "L\xE1pices", "\u7B14"],
  ["Delete Pen", "Supprimer le stylet", "Stift l\xF6schen", "Eliminar l\xE1piz", "\u5220\u9664\u7B14"],
  [
    "Draw with Touch",
    "Dessiner avec la fonction tactile",
    "Mit Toucheingabe zeichnen",
    "Dibujar con funci\xF3n t\xE1ctil",
    "\u7528\u89E6\u6478\u8FDB\u884C\u7ED8\u56FE"
  ],
  [
    "Ink to Shape",
    "Convertir l\u2019encre en forme",
    "Freihand in Form",
    "Entrada de l\xE1piz a forma",
    "\u5C06\u58A8\u8FF9\u8F6C\u6362\u4E3A\u5F62\u72B6"
  ],
  [
    "Ink to Math",
    "Convertir l\u2019encre en \xE9quation",
    "Freihand in Formel",
    "Entrada de l\xE1piz a matem\xE1ticas",
    "\u5C06\u58A8\u8FF9\u8F6C\u6362\u4E3A\u6570\u5B66\u516C\u5F0F"
  ],
  [
    "Ink Replay",
    "Relecture de l\u2019encre",
    "Freihandwiedergabe",
    "Reproducci\xF3n de entrada de l\xE1piz",
    "\u58A8\u8FF9\u91CD\u64AD"
  ],
  ["Highlight Yellow", "Jaune surligneur", "Textmarkergelb", "Amarillo de resaltado", "\u8367\u5149\u9EC4"],
  ["Turquoise", "Turquoise", "T\xFCrkis", "Turquesa", "\u9752\u7EFF\u8272"],
  ["Pink", "Rose", "Rosa", "Rosa", "\u7C89\u7EA2\u8272"],
  ["Gray", "Gris", "Grau", "Gris", "\u7070\u8272"],
  ["Ink", "Encre", "Freihand", "Entrada de l\xE1piz", "\u58A8\u8FF9"],
  ["Drawing canvas", "Zone de dessin", "Zeichenbereich", "Lienzo de dibujo", "\u7ED8\u56FE\u753B\u5E03"],
  [
    "Select ink with Lasso Select or select an ink drawing.",
    "S\xE9lectionnez de l\u2019encre avec la s\xE9lection par lasso ou s\xE9lectionnez un dessin \xE0 l\u2019encre.",
    "W\xE4hlen Sie Freihand mit der Lassoauswahl oder eine Freihandzeichnung aus.",
    "Seleccione entrada de l\xE1piz con Selecci\xF3n de lazo o seleccione un dibujo de entrada de l\xE1piz.",
    "\u8BF7\u7528\u5957\u7D22\u9009\u62E9\u58A8\u8FF9\uFF0C\u6216\u9009\u62E9\u4E00\u4E2A\u58A8\u8FF9\u7ED8\u56FE\u3002"
  ],
  [
    "Ink to Math needs a handwriting recognizer, which this editor does not include.",
    "Convertir l\u2019encre en \xE9quation n\xE9cessite un module de reconnaissance de l\u2019\xE9criture manuscrite, que cet \xE9diteur n\u2019inclut pas.",
    "Freihand in Formel ben\xF6tigt eine Handschrifterkennung, die dieser Editor nicht enth\xE4lt.",
    "Entrada de l\xE1piz a matem\xE1ticas necesita un reconocedor de escritura a mano que este editor no incluye.",
    "\u5C06\u58A8\u8FF9\u8F6C\u6362\u4E3A\u6570\u5B66\u516C\u5F0F\u9700\u8981\u624B\u5199\u8BC6\u522B\u5668\uFF0C\u6B64\u7F16\u8F91\u5668\u672A\u5305\u542B\u3002"
  ],
  [
    "There is no ink on the pages to replay.",
    "Il n\u2019y a pas d\u2019encre \xE0 relire sur les pages.",
    "Auf den Seiten ist keine Freihand zum Wiedergeben vorhanden.",
    "No hay entrada de l\xE1piz en las p\xE1ginas para reproducir.",
    "\u9875\u9762\u4E0A\u6CA1\u6709\u53EF\u91CD\u64AD\u7684\u58A8\u8FF9\u3002"
  ],
  [
    "The pen gallery is full.",
    "La galerie de stylets est pleine.",
    "Der Stiftkatalog ist voll.",
    "La galer\xEDa de l\xE1pices est\xE1 llena.",
    "\u7B14\u5E93\u5DF2\u6EE1\u3002"
  ],
  ["Stencils", "Gabarits", "Schablonen", "Plantillas", "\u6A21\u5177"],
  [
    "Show the ruler and draw straight lines along its edge.",
    "Afficher la r\xE8gle et tracer des lignes droites le long de son bord.",
    "Das Lineal anzeigen und gerade Linien an seiner Kante zeichnen.",
    "Mostrar la regla y dibujar l\xEDneas rectas a lo largo de su borde.",
    "\u663E\u793A\u6807\u5C3A\u5E76\u6CBF\u5176\u8FB9\u7F18\u7ED8\u5236\u76F4\u7EBF\u3002"
  ],
  [
    "Draw ink with this pen. Select it again to change its color and thickness.",
    "Dessinez \xE0 l\u2019encre avec ce stylet. S\xE9lectionnez-le de nouveau pour modifier sa couleur et son \xE9paisseur.",
    "Mit diesem Stift freihand zeichnen. W\xE4hlen Sie ihn erneut aus, um Farbe und St\xE4rke zu \xE4ndern.",
    "Dibuje con este l\xE1piz. Vuelva a seleccionarlo para cambiar su color y grosor.",
    "\u7528\u6B64\u7B14\u7ED8\u5236\u58A8\u8FF9\u3002\u518D\u6B21\u9009\u62E9\u5B83\u53EF\u66F4\u6539\u989C\u8272\u548C\u7C97\u7EC6\u3002"
  ],
  [
    "Select objects and text instead of drawing.",
    "S\xE9lectionnez des objets et du texte au lieu de dessiner.",
    "Objekte und Text ausw\xE4hlen statt zu zeichnen.",
    "Seleccione objetos y texto en lugar de dibujar.",
    "\u9009\u62E9\u5BF9\u8C61\u548C\u6587\u672C\uFF0C\u800C\u4E0D\u662F\u7ED8\u56FE\u3002"
  ],
  [
    "Draw around ink to select it.",
    "Entourez l\u2019encre pour la s\xE9lectionner.",
    "Zeichnen Sie um Freihand herum, um sie auszuw\xE4hlen.",
    "Dibuje alrededor de la entrada de l\xE1piz para seleccionarla.",
    "\u56F4\u7ED5\u58A8\u8FF9\u7ED8\u5236\u4EE5\u5C06\u5176\u9009\u4E2D\u3002"
  ],
  [
    "Erase the ink strokes you touch.",
    "Effacez les traits d\u2019encre que vous touchez.",
    "Die ber\xFChrten Freihandstriche l\xF6schen.",
    "Borre los trazos de entrada de l\xE1piz que toque.",
    "\u64E6\u9664\u6240\u89E6\u53CA\u7684\u58A8\u8FF9\u7B14\u753B\u3002"
  ],
  [
    "Draw with your finger as well as a pen or mouse.",
    "Dessinez avec le doigt, ainsi qu\u2019avec un stylet ou une souris.",
    "Mit dem Finger sowie mit Stift oder Maus zeichnen.",
    "Dibuje con el dedo, adem\xE1s de con un l\xE1piz o un mouse.",
    "\u9664\u4E86\u7B14\u6216\u9F20\u6807\uFF0C\u8FD8\u53EF\u4EE5\u7528\u624B\u6307\u7ED8\u56FE\u3002"
  ],
  [
    "Turn ink you drew into a shape.",
    "Transformez l\u2019encre que vous avez dessin\xE9e en forme.",
    "Gezeichnete Freihand in eine Form umwandeln.",
    "Convierta la entrada de l\xE1piz dibujada en una forma.",
    "\u5C06\u7ED8\u5236\u7684\u58A8\u8FF9\u8F6C\u6362\u4E3A\u5F62\u72B6\u3002"
  ],
  [
    "Turn handwritten math into an equation.",
    "Transformez des math\xE9matiques manuscrites en \xE9quation.",
    "Handschriftliche Mathematik in eine Formel umwandeln.",
    "Convierta matem\xE1ticas escritas a mano en una ecuaci\xF3n.",
    "\u5C06\u624B\u5199\u6570\u5B66\u8F6C\u6362\u4E3A\u516C\u5F0F\u3002"
  ],
  [
    "Watch the ink being drawn again, in the order it was drawn.",
    "Regardez l\u2019encre se dessiner de nouveau, dans l\u2019ordre o\xF9 elle a \xE9t\xE9 trac\xE9e.",
    "Die Freihand in der gezeichneten Reihenfolge erneut entstehen sehen.",
    "Vea c\xF3mo se vuelve a dibujar la entrada de l\xE1piz, en el orden en que se dibuj\xF3.",
    "\u6309\u7ED8\u5236\u987A\u5E8F\u91CD\u65B0\u89C2\u770B\u58A8\u8FF9\u7684\u7ED8\u5236\u8FC7\u7A0B\u3002"
  ],
  ["More Colors...", "Plus de couleurs...", "Weitere Farben...", "M\xE1s colores...", "\u5176\u4ED6\u989C\u8272..."],
  // Word's own table eraser wording, kept the same (that table loads with the Table tabs only).
  ["Eraser", "Gomme", "Radierer", "Borrador", "\u64E6\u9664"],
  [
    "Editing is unavailable.",
    "La modification est indisponible.",
    "Die Bearbeitung ist nicht verf\xFCgbar.",
    "La edici\xF3n no est\xE1 disponible.",
    "\u65E0\u6CD5\u7F16\u8F91\u3002"
  ],
  [
    "Ink can only be drawn on a page with text.",
    "L\u2019encre ne peut \xEAtre dessin\xE9e que sur une page contenant du texte.",
    "Freihand kann nur auf einer Seite mit Text gezeichnet werden.",
    "La entrada de l\xE1piz solo se puede dibujar en una p\xE1gina con texto.",
    "\u53EA\u80FD\u5728\u6709\u6587\u5B57\u7684\u9875\u9762\u4E0A\u7ED8\u5236\u58A8\u8FF9\u3002"
  ],
  [
    "Ink to Shape did not recognize a shape in the selected ink.",
    "Convertir l\u2019encre en forme n\u2019a reconnu aucune forme dans l\u2019encre s\xE9lectionn\xE9e.",
    "Freihand in Form hat in der ausgew\xE4hlten Freihand keine Form erkannt.",
    "Entrada de l\xE1piz a forma no reconoci\xF3 ninguna forma en la entrada de l\xE1piz seleccionada.",
    "\u201C\u5C06\u58A8\u8FF9\u8F6C\u6362\u4E3A\u5F62\u72B6\u201D\u672A\u5728\u6240\u9009\u58A8\u8FF9\u4E2D\u8BC6\u522B\u51FA\u5F62\u72B6\u3002"
  ]
], dictionary = (col) => Object.fromEntries(entries.map((row) => [row[0], row[col]])), enDraw = dictionary(0), frDraw = dictionary(1), deDraw = dictionary(2), esDraw = dictionary(3), zhDraw = dictionary(4);

// src/docx/draw-add-pen.ts
var KINDS = [
  ["pen", "Pen"],
  ["pencil", "Pencil"],
  ["highlighter", "Highlighter"]
];
function openMenu(button) {
  let locale = localeOf(button), menu = document.createElement("div");
  menu.className = "ribbon-popover dve-add-pen-menu", menu.setAttribute("role", "menu"), menu.setAttribute("aria-label", translate(locale, "Add Pen"));
  let items = KINDS.map(([value, label]) => {
    let item = document.createElement("button");
    return item.type = "button", item.className = "dve-add-pen-item", item.setAttribute("role", "menuitem"), item.tabIndex = -1, item.textContent = translate(locale, label), item.addEventListener("click", () => {
      closeRibbonPopover(), button.focus(), emit(button, "ribbon-action", { type: "draw", key: "addPen", value });
    }), item.addEventListener("keydown", (event) => {
      let at = items.indexOf(item), step = event.key === "ArrowDown" ? 1 : event.key === "ArrowUp" ? -1 : 0, next = event.key === "Home" ? 0 : event.key === "End" ? items.length - 1 : at + step;
      !step && event.key !== "Home" && event.key !== "End" || (event.preventDefault(), event.stopPropagation(), items[(next + items.length) % items.length]?.focus());
    }), menu.append(item), item;
  });
  mountPopover(button, menu, button) && items[0]?.focus();
}
function addPenButton() {
  let button = document.createElement("button");
  button.type = "button", button.className = "ribbon-large dve-draw-command dve-add-pen", button.dataset.draw = "addPen", button.dataset.localearialabel = "Add Pen", button.setAttribute("aria-label", "Add Pen"), button.setAttribute("aria-haspopup", "menu"), button.setAttribute("aria-expanded", "false"), button.title = "Add Pen";
  let caption = document.createElement("span");
  return caption.textContent = "Add Pen", button.append(ribbonIcon("addPen", 28), caption, ribbonIcon("caret", 12)), button.addEventListener("click", () => {
    button.disabled || openMenu(button);
  }), button.addEventListener("keydown", (event) => {
    event.key !== "ArrowDown" || button.disabled || (event.preventDefault(), button.getAttribute("aria-expanded") !== "true" && openMenu(button));
  }), button;
}

// src/docx/draw-ribbon.ts
var marker = (element, key) => (element.dataset.draw = key, element);
function defineDrawElements() {
  return registerInkElements();
}
function buildDrawPanel(panel) {
  let pens = document.createElement("office-ui-ink-pens");
  pens.dataset.draw = "pens", pens.addEventListener(
    "office-ink-pen-select",
    (event) => emit(pens, "ribbon-action", {
      type: "draw",
      key: "pen",
      index: event.detail.index
    })
  ), pens.addEventListener("office-ink-pen-change", (event) => {
    let { color, width } = event.detail;
    color && emit(pens, "ribbon-action", { type: "draw", key: "penColor", value: color }), width && emit(pens, "ribbon-action", { type: "draw", key: "thickness", value: width });
  }), pens.addEventListener(
    "office-ink-pen-remove",
    (event) => emit(pens, "ribbon-action", {
      type: "draw",
      key: "removePen",
      index: event.detail.index
    })
  );
  let addPen = addPenButton(), large = (label, icon, action, key) => marker(tool(label, icon, action, { large: true, className: "dve-draw-command" }), key);
  panel.append(
    group(
      "Drawing Tools",
      large("Select", "select", { type: "draw", key: "tool", value: "select" }, "select"),
      large("Lasso Select", "lasso", { type: "draw", key: "tool", value: "lasso" }, "lasso"),
      large("Eraser", "eraser", { type: "draw", key: "tool", value: "eraser" }, "eraser"),
      pens,
      addPen,
      large("Draw with Touch", "drawTouch", { type: "draw", key: "touch" }, "touch")
    ),
    group("Stencils", large("Ruler", "ruler", { type: "draw", key: "ruler" }, "ruler")),
    group(
      "Convert",
      large("Ink to Shape", "inkToShape", { type: "draw", key: "inkToShape" }, "inkToShape"),
      large("Ink to Math", "inkToMath", { type: "draw", key: "inkToMath" }, "inkToMath")
    ),
    group("Replay", large("Ink Replay", "inkReplay", { type: "draw", key: "replay" }, "replay"))
  );
}
var DESCRIPTIONS = {
  select: "Select objects and text instead of drawing.",
  lasso: "Draw around ink to select it.",
  eraser: "Erase the ink strokes you touch.",
  touch: "Draw with your finger as well as a pen or mouse.",
  ruler: "Show the ruler and draw straight lines along its edge.",
  inkToShape: "Turn ink you drew into a shape.",
  inkToMath: "Turn handwritten math into an equation.",
  replay: "Watch the ink being drawn again, in the order it was drawn."
};
function describe(control, locale, reason) {
  control.disabled = !!reason;
  let label = control.dataset.localearialabel ?? control.getAttribute("aria-label") ?? control.title;
  if (reason) {
    let text = translate(locale, reason);
    control.title = `${translate(locale, label)}: ${text}`, control.setAttribute("aria-description", text);
  } else {
    let description = DESCRIPTIONS[control.dataset.draw ?? ""];
    control.title = translate(locale, label), description ? (control.title += `
${translate(locale, description)}`, control.setAttribute("aria-description", translate(locale, description))) : control.removeAttribute("aria-description");
  }
}
function syncDrawRibbon(toolbar, state, availability2, locale) {
  let panel = toolbar.querySelector('[data-ribbon-tab="draw"]');
  if (!panel) return;
  let t = (text) => translate(locale, text), snapshot = state.snapshot, button = (key) => panel.querySelector(`button[data-draw="${key}"]`);
  for (let key of ["select", "lasso", "eraser"]) {
    let control = button(key);
    control && (control.setAttribute("aria-pressed", String(snapshot.tool === key)), describe(control, locale, key === "select" ? void 0 : availability2.draw));
  }
  let touch = button("touch");
  touch && (touch.setAttribute("aria-pressed", String(snapshot.touch)), describe(touch, locale, availability2.draw));
  for (let [key, reason] of [
    ["inkToShape", availability2.inkToShape],
    ["inkToMath", availability2.inkToMath],
    ["replay", availability2.replay]
  ]) {
    let control = button(key);
    control && describe(control, locale, reason);
  }
  button("replay")?.setAttribute("aria-pressed", String(availability2.replaying ?? false));
  let pens = panel.querySelector('office-ui-ink-pens[data-draw="pens"]');
  pens && (pens.labels = inkPensLabels(t, locale), pens.pens = snapshot.pens, pens.selected = snapshot.tool === "pen" ? snapshot.pen : -1, pens.disabled = !!availability2.draw, pens.disabledReason = availability2.draw ? t(availability2.draw) : "");
  let ruler = button("ruler");
  ruler && (ruler.setAttribute("aria-pressed", String(snapshot.ruler)), describe(ruler, locale, availability2.draw));
  let addPen = button("addPen");
  addPen && describe(
    addPen,
    locale,
    availability2.draw ?? (snapshot.pens.length >= 12 ? "The pen gallery is full." : void 0)
  );
}

// src/docx/draw-icons.ts
var DRAW_ICONS = {
  lasso: "M12 4c4.4 0 8 2.2 8 5s-3.6 5-8 5-8-2.2-8-5 3.6-5 8-5z M6 13c-1 2 0 4 2 4 1.5 0 2 1.5 1 3",
  eraser: "M15 4l5 5-9 9H7l-3-3z M11 8l5 5 M10 20h10",
  addPen: "M14 4l4 4-9 9H5v-4z M12 6l4 4 M17 15v6 M14 18h6",
  drawTouch: "M9 11V5a1.5 1.5 0 0 1 3 0v5 M12 9.5a1.5 1.5 0 0 1 3 0v1 M15 10.5a1.5 1.5 0 0 1 3 0V15c0 3-2 6-5.5 6S8 19 6.5 16L5 13.5a1.4 1.4 0 0 1 2.3-1.6L9 14",
  inkToShape: "M3 17c3-6 5 2 8-4 M14 6h7v7h-7z M11 13l3-3",
  inkToMath: "M3 15c2-5 4 3 6-2 M21 5H13l4 5-4 5h8 M10 18h4",
  inkReplay: "M4 17c3-7 6 3 9-4 M15 7l6 4-6 4z"
}, DRAW_GROUP_ICONS = {
  "Drawing Tools": "addPen",
  Stencils: "ruler",
  Convert: "inkToShape",
  Replay: "inkReplay"
};
function registerDrawIcons() {
  Object.assign(ribbonIconPaths, DRAW_ICONS), Object.assign(GROUP_ICONS, DRAW_GROUP_ICONS);
}

// src/docx/draw-actions.ts
var sessions = /* @__PURE__ */ new WeakMap();
function session(core) {
  let current = sessions.get(core);
  if (!current) {
    current = { state: new DrawState() };
    let created = current;
    created.state.onChange(() => {
      created.controller?.sync(), core.refreshControls();
    }), sessions.set(core, current);
  }
  return current;
}
function report(core, error) {
  emit(core.element, "document-error", error);
}
function controller(core) {
  let current = session(core);
  return current.controller ? Promise.resolve(current.controller) : (current.loading ??= Promise.all([import('./draw-controller-LBMYBXS5.js'), loadTools()]).then(
    ([{ DocxDrawController }]) => {
      if (sessions.get(core) === current)
        return current.controller = new DocxDrawController({
          view: () => core.view,
          state: current.state,
          scroller: () => core.shell.canvas,
          pages: () => core.shell.printLayout?.element,
          active: () => core.canEditBody() && core.pages.viewMode === "print",
          locale: () => core.locale,
          reportError: (error) => report(core, error),
          refresh: () => core.refreshControls()
        }), current.controller.sync(), current.controller;
    },
    (cause) => {
      current.loading = void 0, report(core, cause instanceof Error ? cause : new Error(String(cause)));
    }
  ), current.loading);
}
function toPages(core) {
  core.pages.viewMode !== "print" && core.pages.setViewMode("print");
}
function handleDrawAction(core, action) {
  defineDrawElements().catch(
    (cause) => report(core, cause instanceof Error ? cause : new Error(String(cause)))
  );
  let { state } = session(core);
  switch (action.key) {
    case "tool":
      action.value !== "select" && toPages(core), state.setTool(action.value);
      break;
    case "pen":
      toPages(core), state.selectPen(action.index);
      break;
    case "removePen":
      state.removePen(action.index);
      break;
    case "addPen":
      toPages(core), state.addPen(action.value) || report(
        core,
        new Error(translate(core.locale, "The pen gallery is full."))
      );
      break;
    case "penColor":
      state.updatePen({ color: action.value });
      break;
    case "thickness":
      state.updatePen({ width: action.value });
      break;
    case "touch":
      state.setTouch(!state.snapshot.touch);
      break;
    case "ruler":
      state.snapshot.ruler || toPages(core), state.setRuler(!state.snapshot.ruler);
      break;
    case "inkToShape":
      controller(core).then((draw) => {
        draw?.inkToShape(), keepRibbonFocus(core);
      });
      return;
    case "inkToMath":
      import('./ink-equation-RL5HUYCQ.js').then(
        ({ openWordInkEquation }) => openWordInkEquation({
          host: core.element.shadowRoot ?? core.element,
          view: () => core.view,
          locale: () => core.locale,
          heading: "Ink to Math"
        })
      );
      return;
    case "replay":
      toPages(core), controller(core).then((draw) => draw?.replay());
      return;
  }
  (state.canvasTool || state.snapshot.ruler) && controller(core);
}
function keepRibbonFocus(core) {
  requestAnimationFrame(() => {
    let toolbar = core.shell.toolbar, active = toolbar?.getRootNode()?.activeElement, kept = active instanceof HTMLElement && toolbar?.contains(active) && !active.disabled;
    toolbar && !kept && toolbar.querySelector('button[data-draw="lasso"]')?.focus();
  });
}
function availability(core, draw) {
  let reason = core.canEditBody() && !!core.view?.editable ? void 0 : "Editing is unavailable.";
  return {
    draw: reason,
    inkToShape: reason ?? (draw?.hasSelection() ? void 0 : "Select ink with Lasso Select or select an ink drawing."),
    replaying: draw?.replaying ?? false,
    // Ink to Math opens the Ink Equation dialog: it needs the host's recognizer, not a selection.
    inkToMath: reason ?? (inkMathRecognizer() ? void 0 : "Ink to Math needs a handwriting recognizer, which this editor does not include."),
    replay: core.pages.viewMode === "print" && !(draw ? draw.hasInk() || draw.replaying : hasInk(core)) ? "There is no ink on the pages to replay." : void 0
  };
}
function hasInk(core) {
  return !!core.shell.printLayout?.element.querySelector(".dve-print-page [data-ink]");
}
function syncDraw(core) {
  let current = sessions.get(core), toolbar = core.shell.toolbar, state = current?.state ?? new DrawState();
  current?.controller?.sync(), toolbar && syncDrawRibbon(toolbar, state, availability(core, current?.controller), core.locale);
}
function resetDraw(core) {
  sessions.get(core)?.controller?.reset();
}
function destroyDraw(core) {
  sessions.get(core)?.controller?.destroy(), sessions.delete(core);
}

// src/docx/draw-tab.ts
for (let [table, entries2] of [
  [strings.en, enDraw],
  [strings.fr, frDraw],
  [strings.de, deDraw],
  [strings.es, esDraw],
  [strings["zh-CN"], zhDraw]
])
  Object.assign(table, entries2);
function mountDrawPanel(core) {
  registerDrawIcons();
  let toolbar = core.shell.toolbar, panel = toolbar?.querySelector('[data-ribbon-tab="draw"]');
  !toolbar || !panel || panel.childElementCount || (injectDrawStyles(toolbar), buildDrawPanel(panel), localizeElement(panel, core.locale), refitRibbon(toolbar), defineDrawElements().then(
    () => refitRibbon(toolbar),
    (cause) => emit(
      core.element,
      "document-error",
      cause instanceof Error ? cause : new Error(String(cause))
    )
  ));
}

export { destroyDraw, handleDrawAction, mountDrawPanel, resetDraw, syncDraw };
