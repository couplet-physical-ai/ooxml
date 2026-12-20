import { callProvider } from './chunk-6TLAP6L6.js';
import { confirmDialog } from './chunk-NRC5S5AV.js';
import { listBox, el, textInput, invalid, field, text, radios, select } from './chunk-WF4LZ3FD.js';
import { button, showDialog } from './chunk-HTFW6GJW.js';
import './chunk-U4YVPWTS.js';
import './chunk-TETCYCAV.js';
import './chunk-DHWAV7LQ.js';
import { pickFile, XLSX_EDITOR_EVENTS } from './chunk-KELTLSIO.js';
import './chunk-CNLG6MPB.js';
import './chunk-LC3J4FK3.js';
import './chunk-5M7LW5LN.js';
import './chunk-BLDJNF5J.js';
import './chunk-RC3W3CDI.js';
import './chunk-O2P4IQXC.js';
import { breakLink, linkTargetProblem, LinkError, changeLinkSource, setLinkValues, externalLinksOf, startupPromptOf, setStartupPrompt } from 'ooxml-core/xlsx/links';
import { target, dataEditBlock, displayAddress } from 'ooxml-core/xlsx/ui';

async function pickLinkFile(ctx, link) {
  let file = await pickFile(ctx.root);
  if (!file) return;
  let leaf = (/^[a-z][a-z0-9+.-]*:\/\//i.test(link.target) ? link.target.split(/[?#]/, 1)[0] : link.target).split(/[\\/]/).at(-1) ?? "", expected = leaf;
  try {
    expected = decodeURIComponent(leaf);
  } catch {
  }
  if (![leaf, expected].some((name) => name.toLowerCase() === file.name.toLowerCase()))
    throw new Error("Choose the linked file or use Change Source to select another workbook.");
  return file;
}
async function showSource(ctx, workbook, fileName) {
  let choices = workbook.sheets.flatMap(
    (sheet2, i) => sheet2.state === "visible" ? [[String(i), sheet2.name]] : []
  );
  if (!choices.length) throw new Error("The source has no visible sheets.");
  let current = choices.find(([key]) => Number(key) === workbook.activeSheet) ?? choices[0], sheet = select(ctx, choices, current[0], true), grid = el(ctx, "xlsx-editor");
  for (let event of XLSX_EDITOR_EVENTS)
    grid.addEventListener(event, (e) => {
      e.stopPropagation(), e.cancelable && e.preventDefault();
    });
  grid.surfaceOnly = true, grid.googleFonts = false, grid.readOnly = true, grid.locale = ctx.locale(), grid.style.cssText = "display:block;width:100%;height:min(52vh,480px);min-height:140px", grid.fileName = fileName, grid.workbook = workbook, grid.activeSheet = Number(current[0]), sheet.addEventListener("change", () => {
    grid.activeSheet = Number(sheet.value);
  });
  let name = text(ctx, "This workbook is read only.");
  name.prepend(fileName + " \xB7 "), await showDialog(ctx, {
    name: "linked-workbook",
    heading: "Open Source",
    wide: true,
    okLabel: null,
    body: [name, field(ctx, "Sheet:", sheet), grid],
    opened: () => sheet.focus()
  });
}
async function inspectLink(ctx, workbook, index, link, open, current) {
  let provider = ctx.dataSources?.()?.linkedWorkbooks, file = provider ? await callProvider((signal) => provider.resolve({ target: link.target, index, signal })) : await pickLinkFile(ctx, link);
  if (!current()) return;
  if (!file) return provider ? ctx.t("Error: the source could not be found.") : void 0;
  let { loadWorkbook, readLinkedValues } = await import('ooxml-core/xlsx/load');
  if (!current()) return;
  let fileName = file.name || displayAddress(link.target);
  if (open) {
    let linked = await loadWorkbook(file.bytes, { fileName });
    current() && await showSource(ctx, linked, fileName);
    return;
  }
  let cache = await readLinkedValues(workbook, index, file.bytes, fileName);
  if (!current()) return;
  let missing = cache.sheetNames.filter((_, i) => cache.sheets[i]?.refreshError);
  return missing.length ? ctx.t("Missing sheets in {file}: {sheets}", {
    file: fileName,
    sheets: missing.join(", ")
  }) : provider ? ctx.t("Source available.") : ctx.t("Selected file is readable: {file}", { file: fileName });
}

// src/xlsx/dialogs/edit-links.ts
function requireCurrent(ctx, t, index, link) {
  if (ctx.session() !== t.session || index !== void 0 && externalLinksOf(t.workbook)[index] !== link)
    throw new LinkError("missing");
  let blocked = dataEditBlock(ctx);
  if (blocked) throw new Error(ctx.t(blocked));
}
var message = (error) => error instanceof LinkError || error instanceof Error ? error.message : String(error), label = (link, index) => `[${index + 1}] ${displayAddress(link.target) || link.kind}`, PROMPTS = [
  ["userSet", "Let users choose to display the alert or not"],
  ["never", "Don't display the alert and don't update automatic links"],
  ["always", "Don't display the alert and update links"]
];
async function startupPrompt(ctx, t) {
  let group = radios(ctx, "When this workbook opens", PROMPTS, startupPromptOf(t.workbook));
  await showDialog(ctx, {
    name: "startup-prompt",
    heading: "Startup Prompt",
    body: [group.element],
    opened: () => group.inputs.find((i) => i.checked)?.focus(),
    submit: () => (requireCurrent(ctx, t), setStartupPrompt(t.session, group.get()), true)
  });
}
async function updateFrom(ctx, t, index, link, file, active) {
  let { readLinkedValues } = await import('ooxml-core/xlsx/load');
  if (!active()) return false;
  requireCurrent(ctx, t, index, link);
  let cache = await readLinkedValues(t.workbook, index, file.bytes, file.name);
  return active() ? (requireCurrent(ctx, t, index, link), setLinkValues(t.session, index, cache), true) : false;
}
async function changeSource(ctx, t, index, link) {
  let input = textInput(ctx, link.target), picked, browse = button(ctx, "Browse...");
  return browse.addEventListener("click", () => {
    pickFile(ctx.root).then((file) => {
      !file || !input.isConnected || (picked = file, input.value = file.name);
    }).catch((error) => {
      input.isConnected && invalid(ctx, input, message(error));
    });
  }), await showDialog(ctx, {
    name: "change-source",
    heading: "Change Source",
    body: [
      field(ctx, "Change links to:", input),
      text(ctx, "Browse chooses a file on this device and reads its values now.")
    ],
    buttons: [browse],
    opened: () => {
      input.focus(), input.select();
    },
    submit: async () => {
      if (input.removeAttribute("aria-invalid"), linkTargetProblem(input.value)) return invalid(ctx, input, "Enter the file to link to.");
      let address = input.value, file = picked && picked.name === address ? picked : void 0;
      try {
        let { readLinkedValues } = await import('ooxml-core/xlsx/load');
        requireCurrent(ctx, t, index, link);
        let cache = file ? await readLinkedValues(t.workbook, index, file.bytes, file.name) : void 0;
        if (requireCurrent(ctx, t, index, link), !input.isConnected || input.value !== address || file && file !== picked)
          return;
        if (cache?.sheets.some((sheet) => sheet.refreshError)) throw new LinkError("incomplete");
        return t.session.batch("Change link source", () => {
          changeLinkSource(t.session, index, address), cache && setLinkValues(t.session, index, cache);
        }), !0;
      } catch (error) {
        return invalid(ctx, input, message(error));
      }
    }
  }) === true;
}
function openEditLinks(ctx) {
  let found = target(ctx);
  if (!found) return Promise.resolve(void 0);
  let t = found, status = /* @__PURE__ */ new Map(), list = listBox(
    ctx,
    "Source",
    () => sync(),
    () => {
      change();
    }
  ), details = el(ctx, "div", "xve-note");
  details.setAttribute("role", "status");
  let links = () => externalLinksOf(t.workbook), chosen = () => {
    let index = Number(list.value()), link = links()[index];
    return link ? { link, index } : void 0;
  }, update = button(ctx, "Update Values"), check = button(ctx, "Check Status"), open = button(ctx, "Open Source"), busy = false, changeButton = button(ctx, "Change Source..."), breakButton = button(ctx, "Break Link"), prompt = button(ctx, "Startup Prompt..."), provider = ctx.dataSources?.()?.linkedWorkbooks, describe = (link, key) => {
    let sheets = link.sheetNames.length ? link.sheetNames.join(", ") : ctx.t("None"), when = link.updatedAt ? ctx.t("Updated {time}", { time: new Date(link.updatedAt).toLocaleTimeString(ctx.locale()) }) : ctx.t("Values are those saved in the workbook");
    return `${ctx.t("Type")}: ${ctx.t(link.kind === "workbook" ? "Workbook" : "Other link")}. ${ctx.t("Sheets")}: ${sheets}. ${status.get(key) ?? when}`;
  };
  function sync() {
    let pick = chosen(), isBook = pick?.link.kind === "workbook", blocked = dataEditBlock(ctx), reason = blocked ? ctx.t(blocked) : "";
    check.disabled = open.disabled = busy || !pick || !isBook, update.disabled = busy || !pick || !isBook || !!blocked, update.title = reason || (provider ? "" : ctx.t("Choose the linked file to update its values.")), changeButton.disabled = busy || !pick || !isBook || !!blocked, breakButton.disabled = busy || !pick || !isBook || !!blocked, prompt.disabled = busy || !!blocked;
    for (let b of [changeButton, breakButton, prompt]) b.title = reason;
    details.textContent = pick ? describe(pick.link, pick.link.part || String(pick.index)) : ctx.t("This workbook has no links to other files.");
  }
  let refresh = () => {
    let keep = list.value();
    list.setItems(links().map((link, i) => [String(i), label(link, i)]));
    let items = links();
    items.length && list.select(keep !== void 0 && items[Number(keep)] ? keep : "0"), sync();
  };
  async function inspect(show) {
    let pick = chosen();
    if (!pick || busy || pick.link.kind !== "workbook") return;
    let { index, link } = pick, current = () => details.isConnected && ctx.session() === t.session && links()[index] === link && chosen()?.link === link, key = link.part || String(index);
    busy = true, sync();
    try {
      let result = await inspectLink(ctx, t.workbook, index, link, show, current);
      result && current() && status.set(key, result);
    } catch (error) {
      current() && status.set(key, ctx.t(message(error)));
    } finally {
      busy = false, details.isConnected && sync();
    }
  }
  async function updateValues() {
    let pick = chosen();
    if (!pick || pick.link.kind !== "workbook" || busy) return;
    let key = pick.link.part || String(pick.index), current = () => details.isConnected && chosen()?.link === pick.link;
    busy = true, sync();
    try {
      requireCurrent(ctx, t, pick.index, pick.link);
      let file = provider ? await callProvider(
        (signal) => provider.resolve({ target: pick.link.target, index: pick.index, signal })
      ) : await pickLinkFile(ctx, pick.link);
      if (!current() || !provider && !file) return;
      if (!file) status.set(key, ctx.t("Error: the source could not be found."));
      else {
        if (!await updateFrom(ctx, t, pick.index, pick.link, file, current) || !details.isConnected) return;
        status.delete(key), ctx.toast(
          ctx.t("Updated the values of {name}.", { name: displayAddress(pick.link.target) }),
          "info"
        );
      }
    } catch (error) {
      status.set(key, `${ctx.t("Error")}: ${ctx.t(message(error))}`);
    } finally {
      busy = false, details.isConnected && refresh();
    }
  }
  async function change() {
    let pick = chosen();
    !pick || busy || dataEditBlock(ctx) || pick.link.kind !== "workbook" || await changeSource(ctx, t, pick.index, pick.link) && (status.delete(pick.link.part || String(pick.index)), refresh());
  }
  return check.addEventListener("click", () => {
    inspect(false);
  }), open.addEventListener("click", () => {
    inspect(true);
  }), update.addEventListener("click", () => {
    updateValues();
  }), changeButton.addEventListener("click", () => {
    change();
  }), breakButton.addEventListener("click", () => {
    let pick = chosen();
    pick && confirmDialog(ctx, {
      heading: "Break Link",
      message: "Breaking the link replaces formulas that use it with their current values. You can undo this.",
      okLabel: "Break Link"
    }).then((ok) => {
      if (ok) {
        try {
          requireCurrent(ctx, t, pick.index, pick.link);
          let result = breakLink(t.session, pick.index);
          ctx.toast(
            ctx.t("Broke the link: {formulas} formula(s) now hold their values.", {
              formulas: result.formulas
            }),
            "info"
          );
        } catch (error) {
          ctx.toast(ctx.t(message(error)), "warning");
        }
        refresh();
      }
    });
  }), prompt.addEventListener("click", () => {
    startupPrompt(ctx, t);
  }), refresh(), showDialog(ctx, {
    name: "edit-links",
    heading: "Edit Links",
    okLabel: null,
    cancelLabel: "Close",
    wide: true,
    buttons: [update, changeButton, open, breakButton, check, prompt],
    body: [list.element, details],
    opened: () => list.element.focus()
  }).then(() => {
  });
}

export { openEditLinks };
