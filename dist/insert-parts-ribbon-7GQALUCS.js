import { refitRibbon } from './chunk-6IHET2RT.js';
import { panelOf } from './chunk-PRM37JPW.js';
import { menuSelect, stack } from './chunk-MYBHPSZO.js';
import './chunk-BIMWSURU.js';
import './chunk-YT74G3VA.js';
import './chunk-AIVGOBMC.js';
import { emit } from './chunk-KGFONXPF.js';
import { localeOf, findLocalizedControl, localizeElement } from './chunk-Z7YCQDRB.js';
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
import { DOCUMENT_PROPERTY_CHOICES, glossaryEntryKey } from 'ooxml-core/docx';

var outline = (control, d) => control.querySelector("svg path")?.setAttribute("d", d), DESIGN_OPTIONS = [
  ["threeColumns", "Blank (Three Columns)"],
  ["title", "Title"],
  ["titleAndAuthor", "Title and Author"],
  ["centeredTitle", "Centered Title"],
  ["authorAndPage", "Author and Page Number"],
  ["dateAndPage", "Date and Page Number"]
];
function designAction(kind, value) {
  return value === "edit" ? { type: "headerFooterEdit", kind } : value === "remove" ? { type: "headerFooterRemove", kind } : { type: "headerFooter", kind, slot: "default", design: value };
}
var QUICK_PARTS_MENU = [
  ...DOCUMENT_PROPERTY_CHOICES.map((choice) => [
    `property:${choice.id}`,
    `Document Property: ${choice.label}`
  ]),
  ["field", "Field\u2026"],
  ["save", "Save Selection to Quick Part Gallery\u2026"],
  ["organizer", "Building Blocks Organizer\u2026"]
], QUICK_PARTS_DIALOGS = {
  field: "fieldDialog",
  organizer: "buildingBlocks",
  save: "saveQuickPart"
};
function quickPartsMenuAction(value) {
  let [kind = "", rest = ""] = value.split(":");
  return kind in QUICK_PARTS_DIALOGS ? {
    type: "insertParts",
    kind: QUICK_PARTS_DIALOGS[kind]
  } : {
    type: "quickPart",
    command: kind === "entry" || kind === "shared" ? {
      kind: "entry",
      key: decodeURIComponent(rest),
      ...kind === "shared" ? { shared: true } : {}
    } : { kind: "property", id: rest }
  };
}
function signatureLineMenu() {
  let wrap = menuSelect(
    "Signature line",
    "bookmark",
    [
      ["setup", "Signature Line\u2026"],
      ["sign", "Sign\u2026"]
    ],
    (value) => ({ type: "insertParts", kind: value === "sign" ? "sign" : "signatureSetup" }),
    { inline: true, momentary: true }
  ), sign = wrap.querySelector('option[value="sign"]');
  return sign && (sign.disabled = true, sign.dataset.signLine = ""), outline(wrap, "M5 4h14v16H5z M8 10l5 5 M13 10l-5 5 M8 18h8"), wrap;
}
var groupLabelled = (insert, label) => [...insert.querySelectorAll(".ribbon-group")].find(
  (el) => el.dataset.label === label
), translations = (locale) => locale === "en" ? Promise.resolve() : import('./insert-parts-translations-MJVOSGOM.js');
async function mountInsertParts(root) {
  let insert = panelOf(root, "insert");
  if (!insert || insert.dataset.insertParts !== void 0) return;
  insert.dataset.insertParts = "";
  let locale = localeOf(root);
  await translations(locale);
  let added = [], text = groupLabelled(insert, "Text");
  if (text) {
    let quick = menuSelect("Quick Parts", "coverPage", QUICK_PARTS_MENU, quickPartsMenuAction, {
      inline: true,
      momentary: true
    });
    outline(quick, "M5 4h14v16H5z M8 8h8 M8 12h8 M8 16h4 M16 15l2 2 M14 14l4 4");
    let part = (label) => {
      let control = findLocalizedControl(text, label);
      return control?.closest(".ribbon-menu") ?? control ?? void 0;
    }, pick = (...items) => items.filter((item) => !!item), iconOnly = (label) => {
      let item = part(label);
      if (item)
        return item.classList.remove("ribbon-menu-inline"), item.classList.contains("ribbon-menu") && item.classList.add("ribbon-menu-compact"), item.querySelector(":scope > span")?.remove(), item.title ||= label, item.style.width = "32px", item.style.minWidth = "0", item;
    }, keep = (el) => (el.classList.remove("ribbon-menu-inline"), el.classList.add("ribbon-menu-compact"), el.querySelector(":scope > span")?.remove(), el.style.width = "32px", el), sign = signatureLineMenu();
    added.push(keep(quick), keep(sign));
    let first = stack(...pick(quick, iconOnly("WordArt"), iconOnly("Drop cap"))), second = stack(...pick(sign, iconOnly("Date and time"), iconOnly("Object"))), third = stack(...pick(iconOnly("Text box"), iconOnly("Content control")));
    for (let old of text.querySelectorAll(".ribbon-stack"))
      old.childElementCount || old.remove();
    text.prepend(first, second, third), added.push(first, second, third);
  }
  let media = groupLabelled(insert, "Media"), video = media?.querySelector("button");
  media && video && (video.dataset.action = JSON.stringify({ type: "insertParts", kind: "onlineVideo" }), video.disabled = false, video.removeAttribute("data-unavailable"), video.removeAttribute("data-localeariadescription"), video.title = "Online Video", media.dataset.onlineVideo = "", added.push(media));
  for (let [kind, label] of [
    ["header", "Header"],
    ["footer", "Footer"]
  ]) {
    let select = findLocalizedControl(root, label);
    if (!select) continue;
    let anchor = select.options[1] ?? null;
    for (let [value, name] of DESIGN_OPTIONS)
      select.insertBefore(new Option(name, value), anchor);
    for (let [value, name] of [
      ["edit", kind === "header" ? "Edit Header" : "Edit Footer"],
      ["remove", kind === "header" ? "Remove Header" : "Remove Footer"]
    ])
      select.append(new Option(name, value));
    select.parentElement?.addEventListener(
      "change",
      (event) => {
        event.target !== select || ["blank", "first", "even"].includes(select.value) || (event.stopImmediatePropagation(), emit(select, "ribbon-action", designAction(kind, select.value)), select.selectedIndex = -1);
      },
      true
    ), added.push(select);
  }
  for (let el of added) localizeElement(el, locale);
  new MutationObserver(() => {
    let next = localeOf(root);
    translations(next).then(() => localizeElement(root, next));
  }).observe(root, { attributeFilter: ["data-editor-locale"] }), syncInsertParts(root, void 0, []), root.dispatchEvent(new CustomEvent("insert-parts-ready"));
}
var MENU_ENTRIES = 12;
function syncInsertParts(toolbar, glossary, videoHosts, shared = [], canSign = false) {
  for (let option of toolbar.querySelectorAll("option[data-sign-line]"))
    option.disabled = !canSign;
  let changed = false;
  for (let el of toolbar.querySelectorAll("[data-online-video]")) {
    let hide = videoHosts.length === 0;
    changed ||= el.hidden !== hide, el.hidden = hide, el.style.display = hide ? "none" : "";
  }
  changed && refitRibbon(toolbar);
  let select = findLocalizedControl(toolbar, "Quick Parts");
  if (!select) return;
  let entries = [
    ...(glossary ?? []).map((entry) => ({ entry, source: "entry" })),
    ...shared.map((entry) => ({ entry, source: "shared" }))
  ].filter(({ entry }) => entry.gallery === "docParts").slice(0, MENU_ENTRIES), signature = JSON.stringify(
    entries.map(({ entry, source }) => [source, glossaryEntryKey(entry), entry.description])
  );
  if ((select.dataset.entries ?? "[]") === signature) return;
  select.dataset.entries = signature;
  for (let old of select.querySelectorAll("option[data-entry]")) old.remove();
  let first = select.options[0] ?? null;
  for (let { entry, source } of entries) {
    let option = new Option(
      entry.name,
      `${source}:${encodeURIComponent(glossaryEntryKey(entry))}`
    );
    option.dataset.entry = "", entry.description && (option.title = entry.description), select.insertBefore(option, first);
  }
  select.selectedIndex = -1;
}

export { mountInsertParts, quickPartsMenuAction, syncInsertParts };
