import { hiddenRibbonTabs, FILE_RIBBON_TAB, isCapabilityEnabled, capabilityHiddenActions } from 'ooxml-core/embedding';
import { EXCEL_BACKSTAGE_COMMANDS, EXCEL_CAPABILITY_COMMANDS, EXCEL_CAPABILITY_BACKSTAGE_PAGES, activeRef, selectionRef } from 'ooxml-core/xlsx/ui';

// src/xlsx/customization.ts

// src/xlsx/help-links.ts
function safeLinkUrl(url, schemes = ["https:", "mailto:"]) {
  try {
    let parsed = new URL(url);
    return schemes.includes(parsed.protocol) ? parsed.href : void 0;
  } catch {
    return;
  }
}
var helpLinkUsable = (link) => typeof link == "function" || typeof link == "string" && safeLinkUrl(link) !== void 0;
function followHelpLink(doc, link) {
  if (typeof link == "function") return link();
  let url = link ? safeLinkUrl(link) : void 0;
  url && doc.defaultView?.open(url, "_blank", "noopener,noreferrer");
}

// src/xlsx/customization.ts
function resolveExcelCustomization(customization) {
  let capabilities = customization?.capabilities, set = (map) => new Set(capabilityHiddenActions(capabilities, map)), hiddenTabs = hiddenRibbonTabs(customization?.ribbon), fileHidden = hiddenTabs.has(FILE_RIBBON_TAB), commands = set(EXCEL_CAPABILITY_COMMANDS);
  if (fileHidden) for (let id of EXCEL_BACKSTAGE_COMMANDS) commands.add(id);
  let hiddenHelp = /* @__PURE__ */ new Set();
  for (let key of ["help", "training", "feedback"])
    helpLinkUsable(customization?.help?.[key]) || hiddenHelp.add(`help.${key}`);
  return {
    canEdit: isCapabilityEnabled(capabilities, "edit"),
    commands,
    backstagePages: set(EXCEL_CAPABILITY_BACKSTAGE_PAGES),
    extraPages: customization?.backstage?.extraPages ?? [],
    menuCommands: customization?.contextMenu?.extraCommands ?? [],
    hiddenTabs,
    fileHidden,
    hiddenHelp,
    proofing: customization?.proofing ?? {},
    account: customization?.account,
    help: customization?.help ?? {},
    people: customization?.people
  };
}
var EMPTY_EXCEL_CUSTOMIZATION = resolveExcelCustomization(), registry = /* @__PURE__ */ new WeakMap();
function provideCustomization(ctx, read) {
  registry.set(ctx, read);
}
function customizationOf(ctx) {
  return registry.get(ctx)?.() ?? EMPTY_EXCEL_CUSTOMIZATION;
}
function hostMenu(ctx, menu, sheet) {
  let commands = customizationOf(ctx).menuCommands;
  if (!commands.length) return {};
  let selection = ctx.selection.get(), context = {
    menu,
    sheet,
    sheetName: ctx.workbook()?.sheets[sheet]?.name ?? "",
    ref: selectionRef(selection),
    active: activeRef(selection),
    readOnly: ctx.readOnly()
  };
  return { host: { commands, context } };
}

export { EMPTY_EXCEL_CUSTOMIZATION, customizationOf, followHelpLink, hostMenu, provideCustomization, resolveExcelCustomization };
