import { formDialog, note } from './chunk-ZAV764CP.js';
import './chunk-3KBFP3ZH.js';
import { selectOf, textInput, checkbox, dialogButton, labelled } from './chunk-YWXTCBDD.js';
import { localizeElement, translate } from './chunk-Z7YCQDRB.js';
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
import { docPropertyResult, docInfoFieldResult, DOCUMENT_PROPERTY_CHOICES, resolveWebVideo } from 'ooxml-core/docx';

var MAX_VIDEO_QUERY_LENGTH = 200, MAX_VIDEO_RESULTS = 25;
function allowedVideoResults(results, hosts) {
  let seen = /* @__PURE__ */ new Set(), allowed = [];
  for (let result of results) {
    if (allowed.length >= MAX_VIDEO_RESULTS) break;
    if (typeof result?.url != "string" || typeof result.title != "string") continue;
    let resolved = resolveWebVideo(result.url, hosts);
    if (!resolved.ok || seen.has(resolved.spec.url)) continue;
    seen.add(resolved.spec.url);
    let thumbnail = safeThumbnail(result.thumbnailUrl);
    allowed.push({
      title: result.title.slice(0, 300),
      url: resolved.spec.url,
      ...thumbnail ? { thumbnailUrl: thumbnail } : {},
      ...typeof result.publisher == "string" ? { publisher: result.publisher.slice(0, 120) } : {},
      ...Number.isFinite(result.durationSeconds) && result.durationSeconds >= 0 ? { durationSeconds: Math.round(result.durationSeconds) } : {}
    });
  }
  return allowed;
}
function safeThumbnail(url) {
  if (typeof url == "string")
    try {
      let parsed = new URL(url);
      return parsed.protocol === "https:" && !parsed.username && !parsed.password ? parsed.href : void 0;
    } catch {
      return;
    }
}
function formatVideoDuration(seconds) {
  let h = Math.floor(seconds / 3600), m = Math.floor(seconds % 3600 / 60), s = seconds % 60, two = (value) => String(value).padStart(2, "0");
  return h ? `${h}:${two(m)}:${two(s)}` : `${m}:${two(s)}`;
}

// src/docx/online-video-search-panel.ts
var t = (locale, key) => translate(locale, key);
function createVideoSearchPanel(hosts, choose) {
  let element = document.createElement("section");
  element.className = "dve-online-video-search";
  let query = textInput();
  query.type = "search", query.maxLength = MAX_VIDEO_QUERY_LENGTH;
  let search = dialogButton("Search"), status = document.createElement("p");
  status.setAttribute("role", "status");
  let list = document.createElement("ul");
  list.setAttribute("role", "listbox"), list.style.cssText = "list-style:none;margin:0;padding:0;max-height:16em;overflow:auto";
  let label = labelled("Search", query), row = document.createElement("div");
  row.style.cssText = "display:flex;gap:.5em;align-items:end", row.append(label, search), element.append(row, status, list);
  let provider, locale = "en", pending, show = (results, found) => {
    list.replaceChildren(
      ...results.map((result) => {
        let item = document.createElement("li"), button = document.createElement("button");
        if (button.type = "button", button.setAttribute("role", "option"), button.style.cssText = "display:flex;gap:.5em;width:100%;text-align:start;align-items:center;padding:.25em", result.thumbnailUrl) {
          let image = document.createElement("img");
          image.src = result.thumbnailUrl, image.alt = "", image.width = 96, image.height = 54, image.loading = "lazy", image.referrerPolicy = "no-referrer", button.append(image);
        }
        let text = document.createElement("span"), title = document.createElement("strong");
        title.textContent = result.title;
        let meta = document.createElement("small");
        return meta.style.display = "block", meta.textContent = [
          result.publisher,
          result.durationSeconds === void 0 ? void 0 : formatVideoDuration(result.durationSeconds),
          new URL(result.url).hostname
        ].filter(Boolean).join(" \xB7 "), text.append(title, meta), button.append(text), button.addEventListener("click", () => choose(result)), item.append(button), item;
      })
    ), status.textContent = results.length ? found > results.length ? t(locale, "Some results are hidden because their site is not allowed.") : "" : t(locale, found ? "No results come from an allowed site." : "No videos were found.");
  }, run = async () => {
    let words = query.value.trim().slice(0, MAX_VIDEO_QUERY_LENGTH);
    if (!provider || !words) return;
    pending?.abort();
    let controller = new AbortController();
    pending = controller, status.textContent = t(locale, "Searching\u2026"), list.replaceChildren(), search.disabled = true;
    try {
      let results = await provider.search(words, { signal: controller.signal, locale });
      if (pending !== controller) return;
      let found = Array.isArray(results) ? results : [];
      show(allowedVideoResults(found, hosts()), found.length);
    } catch {
      pending === controller && (status.textContent = t(locale, "The video search is not available right now."));
    } finally {
      pending === controller && (pending = void 0, search.disabled = false);
    }
  };
  return search.addEventListener("click", () => {
    run();
  }), query.addEventListener("keydown", (event) => {
    event.key === "Enter" && (event.preventDefault(), event.stopPropagation(), run());
  }), {
    element,
    reset(next, nextLocale) {
      pending?.abort(), pending = void 0, provider = next, locale = nextLocale, element.hidden = !next, query.value = "", search.disabled = false, status.textContent = "", list.replaceChildren(), label.querySelector("span").textContent = next ? `${t(locale, "Search")} ${next.name}`.slice(0, 80) : "", localizeElement(search, locale);
    },
    cancel() {
      pending?.abort(), pending = void 0;
    }
  };
}

// src/docx/insert-parts-more-dialogs.ts
var COMPUTED_FIELDS = [
  ["AUTHOR", "Author", "AUTHOR"],
  ["COMMENTS", "Comments", "COMMENTS"],
  ["COMPARE", "Compare", "COMPARE 1 = 1"],
  ["CREATEDATE", "CreateDate", 'CREATEDATE \\@ "M/d/yyyy h:mm:ss am/pm"'],
  ["DATE", "Date", 'DATE \\@ "M/d/yyyy"'],
  ["DOCPROPERTY", "DocProperty", ""],
  ["EDITTIME", "EditTime", "EDITTIME"],
  ["FILENAME", "FileName", "FILENAME"],
  ["=", "= (Formula)", "="],
  ["IF", "If", 'IF 1 = 1 "Yes" "No"'],
  ["KEYWORDS", "Keywords", "KEYWORDS"],
  ["LASTSAVEDBY", "LastSavedBy", "LASTSAVEDBY"],
  ["NUMCHARS", "NumChars", "NUMCHARS"],
  ["NUMPAGES", "NumPages", "NUMPAGES"],
  ["NUMWORDS", "NumWords", "NUMWORDS"],
  ["PAGE", "Page", "PAGE"],
  ["PRINTDATE", "PrintDate", 'PRINTDATE \\@ "M/d/yyyy h:mm:ss am/pm"'],
  ["QUOTE", "Quote", 'QUOTE ""'],
  ["REVNUM", "RevNum", "REVNUM"],
  ["SAVEDATE", "SaveDate", 'SAVEDATE \\@ "M/d/yyyy h:mm:ss am/pm"'],
  ["SECTION", "Section", "SECTION"],
  ["SECTIONPAGES", "SectionPages", "SECTIONPAGES"],
  ["SUBJECT", "Subject", "SUBJECT"],
  ["TIME", "Time", 'TIME \\@ "h:mm am/pm"'],
  ["TITLE", "Title", "TITLE"]
], UNAVAILABLE_FIELDS = ["DDE", "IncludePicture", "IncludeText", "Link"];
function createFieldDialog(host) {
  let names = document.createElement("select");
  names.size = 10, names.style.minHeight = "13em";
  for (let [value, label] of COMPUTED_FIELDS) names.append(new Option(label, value));
  for (let label of UNAVAILABLE_FIELDS) {
    let option = new Option(label, label);
    option.disabled = true, names.append(option);
  }
  let property = selectOf([]), code = textInput();
  code.spellcheck = false;
  let preserve = checkbox("Preserve formatting during updates"), ok = dialogButton("OK", true), cancel = dialogButton("Cancel"), propertyRow = labelled("Property", property), sync = () => {
    propertyRow.hidden = names.value !== "DOCPROPERTY";
    let chosen = COMPUTED_FIELDS.find(([value]) => value === names.value);
    code.value = names.value === "DOCPROPERTY" ? `DOCPROPERTY ${quoted(property.value)}` : chosen?.[2] ?? "";
  };
  return names.addEventListener("change", sync), property.addEventListener("change", sync), formDialog(host, {
    title: "Field",
    className: "dve-field-dialog",
    content: [
      labelled("Field names", names),
      propertyRow,
      labelled("Field codes", code),
      preserve.wrapper,
      note("Fields shown in grey are not computed by this editor.")
    ],
    ok,
    cancel,
    first: names,
    inputs: [names, property, code],
    reset() {
      let custom = host.properties().custom.map((item) => item.name), builtIn = DOCUMENT_PROPERTY_CHOICES.map((choice) => choice.label);
      return property.replaceChildren(...[...builtIn, ...custom].map((label) => new Option(label, label))), names.selectedIndex = COMPUTED_FIELDS.findIndex(([value]) => value === "DOCPROPERTY"), preserve.input.checked = true, sync(), true;
    },
    valid: () => code.value.trim() !== "" && code.value.trim() !== "=",
    apply() {
      let instruction = code.value.trim(), merge = preserve.input.checked && !/\\\*\s*mergeformat/i.test(instruction), instr = ` ${instruction}${merge ? " \\* MERGEFORMAT" : ""} `, properties = host.properties(), result = docPropertyResult(instr, properties) ?? docInfoFieldResult(instr, properties);
      return host.insertField(instr, result?.trim() ? result : " "), true;
    }
  });
}
var quoted = (name) => /^\S+$/.test(name) ? name : `"${name.replace(/"/g, "")}"`;
function createOnlineVideoDialog(host) {
  let embed = document.createElement("textarea");
  embed.rows = 3, embed.spellcheck = false;
  let allowed = note(""), message = note("");
  message.setAttribute("role", "alert");
  let ok = dialogButton("Insert", true), cancel = dialogButton("Cancel"), locale = "en", check = () => resolveWebVideo(embed.value, host.onlineVideoHosts()), search = createVideoSearchPanel(host.onlineVideoHosts, (result) => {
    embed.value = result.url, embed.dispatchEvent(new Event("input")), embed.focus();
  }), dialog = formDialog(host, {
    title: "Insert Video",
    className: "dve-online-video-dialog",
    content: [search.element, labelled("Video embed code or address", embed), allowed, message],
    ok,
    cancel,
    first: embed,
    inputs: [embed],
    reset() {
      return embed.value = "", allowed.textContent = `${translate(locale, "Allowed sites")}: ${host.onlineVideoHosts().join(", ")}`, message.textContent = "", search.reset(host.onlineVideoSearch(), locale), host.onlineVideoHosts().length > 0;
    },
    valid() {
      let result = embed.value.trim() ? check() : void 0;
      return message.textContent = !result || result.ok ? "" : result.reason === "host" ? "This video site is not allowed by the host of this editor." : "Paste an embed code or an https address of the video player.", localizeElement(message, locale), !!result?.ok;
    },
    apply() {
      let result = check();
      return result.ok ? (search.cancel(), host.insertWebVideo(result.spec), true) : false;
    }
  });
  return {
    ...dialog,
    setLocale(next) {
      locale = next, dialog.setLocale(next);
    },
    get isOpen() {
      return dialog.isOpen;
    }
  };
}

export { createFieldDialog, createOnlineVideoDialog };
