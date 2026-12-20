import { outlineSelectionPlugin, outlineKey } from './chunk-FTEAWTG2.js';
import { focusView } from './chunk-PZBPXGA7.js';
import { mountViewStyle } from './chunk-XKXWONYI.js';
import { refitRibbon } from './chunk-6IHET2RT.js';
import { panelOf, setTabHidden, selectTab, selectedTab } from './chunk-PRM37JPW.js';
import { select, group, stack, row, tool } from './chunk-MYBHPSZO.js';
import './chunk-BIMWSURU.js';
import './chunk-YT74G3VA.js';
import './chunk-AIVGOBMC.js';
import './chunk-KGFONXPF.js';
import { localizeElement, translateTemplate, translate } from './chunk-Z7YCQDRB.js';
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
import { indexOutline, visibleOutline, OUTLINE_BODY, outlineParagraphs, canChangeOutlineLevel, outlinePeer, trackedOutlineMoveRefusal, setOutlineLevel, changeOutlineLevel, dispatchIsolatedCommand, trackedMoveOutline, moveOutline, forcesTrackChanges } from 'ooxml-core/docx/ui';
import { DecorationSet, Decoration } from 'prosemirror-view';
import { DocAttrStep } from 'prosemirror-transform';

// src/docx/view-outline-ribbon.ts
function mountOutlineRibbon(toolbar, locale) {
  let panel = panelOf(toolbar, "outlining");
  if (!panel) return;
  let optionLocale, controls = /* @__PURE__ */ new Map(), command = (key, caption, icon, label = caption, size) => {
    let control = tool(
      label,
      icon,
      { type: "outline", key },
      {
        caption,
        name: caption,
        inline: size === "inline",
        large: size === "large"
      }
    );
    return controls.set(key, { control, label }), control;
  }, levels = Array.from({ length: 9 }, (_, i) => [
    String(i + 1),
    String(i + 1)
  ]), levelSelect = select("Show Level", [...levels, ["10", "All Levels"]], (value) => ({
    type: "outline",
    key: "level",
    value: Number(value)
  })), paragraphLevel = select("Outline Level", [...levels, ["10", "Body Text"]], (value) => ({
    type: "outline",
    key: "paragraphLevel",
    value: Number(value)
  }));
  controls.set("paragraphLevel", { control: paragraphLevel, label: "Outline Level" });
  let show = document.createElement("label");
  return show.className = "dve-outline-filter", show.append("Show Level", levelSelect), panel.append(
    group(
      "Outline Tools",
      stack(
        row(
          command("promote", "Promote", "promote", "Promote in Outline"),
          paragraphLevel,
          command("demote", "Demote", "demote", "Demote in Outline")
        ),
        row(
          command("up", "Move Up", "moveUp", "Move Up in Outline"),
          command("down", "Move Down", "moveDown", "Move Down in Outline"),
          command("expand", "Expand", "next"),
          command("collapse", "Collapse", "previous")
        )
      ),
      stack(
        show,
        command("format", "Show Text Formatting", "formatPainter", void 0, "inline"),
        command("firstLine", "Show First Line Only", "lineNumbers", void 0, "inline")
      )
    ),
    group("Close", command("close", "Close Outline View", "close", void 0, "large"))
  ), localizeElement(panel, locale), setTabHidden(toolbar, "outlining", "contextual", false), selectTab(toolbar, "outlining"), refitRibbon(toolbar), {
    sync(nextLevel, formatting, firstLine, { enabled, reasons, levels: levels2, paragraphLevel: selectedLevel }, locale2) {
      levelSelect.value = String(nextLevel), paragraphLevel.value = selectedLevel === void 0 ? "" : String(selectedLevel);
      for (let option of paragraphLevel.options)
        option.disabled = !levels2.has(Number(option.value));
      if (locale2 !== optionLocale) {
        optionLocale = locale2;
        for (let control of [levelSelect, paragraphLevel])
          for (let option of control.options)
            Number(option.value) < 10 && (option.textContent = translateTemplate(locale2, "outline.levelNumber", {
              level: option.value
            }));
      }
      for (let [key, { control, label }] of controls) {
        let pressed = key === "format" ? formatting : key === "firstLine" ? firstLine : void 0;
        if (pressed !== void 0 && control.setAttribute("aria-pressed", String(pressed)), control.disabled = !enabled.has(key), control.disabled) {
          let reason = translate(
            locale2,
            reasons.get(key) ?? "Unavailable for the current selection"
          );
          control.title = reason, control.setAttribute("aria-description", reason);
        } else
          control.removeAttribute("aria-description"), control.title = translate(locale2, label);
      }
    },
    dispose() {
      selectedTab(toolbar) === "outlining" && selectTab(toolbar, "view"), setTabHidden(toolbar, "outlining", "contextual", true), panel.replaceChildren(), refitRibbon(toolbar);
    }
  };
}
var MOVE_REASONS = {
  content: "outline.reason.trackedMoveContent",
  revisions: "outline.reason.trackedMoveRevisions",
  boundary: "outline.reason.trackedMoveBoundary"
}, tracksOutlineEdits = (model) => !!model.trackChanges || forcesTrackChanges(model.protection);
function canEdit(context) {
  let { protection } = context.model;
  return context.editable && (!protection?.enforced || forcesTrackChanges(protection));
}
function sharedLevel(context, tr) {
  return !!(tr && !(context.collaborating && tr.steps.some((step) => step instanceof DocAttrStep)));
}
function outlineLevelEdit(state, context, paragraphs, change) {
  if (!canEdit(context)) return;
  let tr = "level" in change ? setOutlineLevel(state, context.model, paragraphs, change.level) : changeOutlineLevel(state, context.model, paragraphs, change.direction);
  return sharedLevel(context, tr) ? tr : void 0;
}
function outlineMoveEdit(state, context, entries, entry, direction) {
  if (canEdit(context))
    return tracksOutlineEdits(context.model) || context.forcesTracking === true ? trackedMoveOutline(state, entries, entry, direction, {
      author: context.author || "Author",
      ...context.revisionIds ? { nextId: context.revisionIds } : {}
    }) : moveOutline(state, entries, entry, direction);
}
function outlineAvailability(state, context, entries, entry, collapsed) {
  let enabled = /* @__PURE__ */ new Set(["firstLine", "format", "close"]), reasons = /* @__PURE__ */ new Map(), levels = /* @__PURE__ */ new Set(), result = { enabled, reasons, levels, paragraphLevel: void 0 };
  if (!entry || (entry.end > entry.index + 1 && enabled.add(collapsed.has(entry.id) ? "expand" : "collapse"), !canEdit(context))) return result;
  let paragraphs = outlineParagraphs(state, entries);
  if (paragraphs.length) {
    let first = paragraphs[0]?.level;
    paragraphs.every((paragraph) => paragraph.level === first) && (result.paragraphLevel = first);
    for (let level = 1; level <= OUTLINE_BODY; level++)
      (paragraphs.every((paragraph) => paragraph.level === level) || outlineLevelEdit(state, context, paragraphs, { level })) && levels.add(level);
    levels.size && enabled.add("paragraphLevel");
  }
  for (let [key, direction] of [
    ["promote", -1],
    ["demote", 1]
  ])
    paragraphs.some((paragraph) => canChangeOutlineLevel(paragraph, direction)) && (outlineLevelEdit(state, context, paragraphs, { direction }) ? enabled.add(key) : reasons.set(key, "outline.reason.sharedStyle"));
  let end = entries[entry.end]?.pos ?? state.doc.content.size;
  if (state.selection.to >= end) return result;
  for (let [key, direction] of [
    ["up", -1],
    ["down", 1]
  ]) {
    if (!outlinePeer(entries, entry, direction)) continue;
    let refusal = tracksOutlineEdits(context.model) || context.forcesTracking === true ? trackedOutlineMoveRefusal(state, entries, entry, direction) : void 0;
    refusal ? reasons.set(key, MOVE_REASONS[refusal]) : enabled.add(key);
  }
  return result;
}

// raw-css:src/docx/styles/view-outline.css?raw
var view_outline_default = `.dve-canvas[data-document-view='outline'] {
	background: var(--surface);
	padding: clamp(0.75rem, 3vw, 2rem);
}
[data-document-view='outline'] > .dve-paper {
	width: calc(100% / var(--dve-zoom, 1)) !important;
	min-height: 0 !important;
	padding: 0 !important;
	column-count: auto !important;
	box-shadow: none;
}
[data-document-view='outline'] > :is(.dve-header-footer-slot, .dve-notes-container),
[data-document-view='outline'] .ProseMirror > .dve-outline-hidden {
	display: none !important;
}
[data-document-view='outline'] .ProseMirror > p.dve-outline-block {
	position: relative;
	margin-inline-start: min(var(--dve-outline-indent), 24%) !important;
	padding-inline-start: 1.25rem;
	overflow-wrap: anywhere;
}
[data-document-view='outline'] .ProseMirror > table.dve-outline-block {
	max-inline-size: 100%;
}
.dve-outline-marker {
	position: absolute;
	inset-block-start: 0.12em;
	inset-inline-start: 0;
	display: grid;
	place-items: center;
	box-sizing: border-box;
	width: 0.85rem;
	height: 0.85rem;
	font:
		12px/1 system-ui,
		sans-serif;
	text-indent: 0;
	pointer-events: none;
}
.dve-outline-marker:not([data-marker='bullet']) {
	border: 1px solid currentColor;
	border-radius: 2px;
}
.dve-outline-marker[data-marker='plus']::before {
	content: '+';
}
.dve-outline-marker[data-marker='minus']::before {
	content: '\u2212';
}
.dve-outline-marker[data-marker='bullet']::before {
	content: '\u2022';
}
[data-outline-first-line] .dve-outline-block[data-outline-body] {
	display: -webkit-box;
	-webkit-box-orient: vertical;
	-webkit-line-clamp: 1;
	overflow: hidden;
}
[data-outline-plain]
	.ProseMirror
	:is(.dve-outline-block, .dve-outline-block :not(.dve-outline-marker)) {
	font: inherit !important;
	color: inherit !important;
	text-decoration: none !important;
	background-color: transparent !important;
	letter-spacing: normal !important;
	text-shadow: none !important;
}
.ribbon-group[data-label='Outline Tools'] {
	flex-wrap: nowrap;
	max-width: none;
}
.ribbon-group[data-label='Outline Tools'] .ribbon-row {
	flex: none;
}
.ribbon-group[data-label='Outline Tools'] :is(select, button.ribbon-inline) {
	height: 24px;
}
.dve-outline-filter {
	display: flex;
	align-items: center;
	gap: 0.5rem;
	padding-inline: 6px;
	white-space: nowrap;
}
`;

// src/docx/view-outline.ts
function mountView(host) {
  let style = mountViewStyle(host, view_outline_default), { canvas, toolbar } = host, ribbon = toolbar && mountOutlineRibbon(toolbar, host.locale()), collapsed = /* @__PURE__ */ new Set(), level = OUTLINE_BODY, formatting = true, firstLine = false, current, disposed = false, plugin = outlineSelectionPlugin((doc) => {
    let entries = indexOutline(doc, host.model()), visibility = visibleOutline(entries, level, collapsed), decorations = DecorationSet.create(
      doc,
      entries.flatMap((entry) => {
        let heading = entry.level < OUTLINE_BODY, visible = visibility[entry.index], attrs = {
          class: visible ? "dve-outline-block" : "dve-outline-hidden"
        };
        heading ? (attrs.role = "heading", attrs["aria-level"] = String(entry.level)) : entry.node.type.name === "paragraph" && (attrs["data-outline-body"] = "");
        let decorations2 = [];
        if (entry.node.type.name === "paragraph" && (attrs.style = `--dve-outline-indent:${entry.indent * 1.1}rem`, visible)) {
          let marker = entry.end <= entry.index + 1 ? "bullet" : collapsed.has(entry.id) ? "plus" : "minus";
          decorations2.push(
            Decoration.widget(
              entry.pos + 1,
              (view) => {
                let glyph = view.dom.ownerDocument.createElement("span");
                return glyph.className = "dve-outline-marker", glyph.dataset.marker = marker, glyph.setAttribute("aria-hidden", "true"), glyph;
              },
              { side: -1, key: marker, ignoreSelection: true }
            )
          );
        }
        return decorations2.push(Decoration.node(entry.pos, entry.pos + entry.node.nodeSize, attrs)), decorations2;
      })
    );
    return { entries, visible: visibility, decorations, collapsed };
  }), context = (view) => ({
    editable: view.editable,
    model: host.model(),
    collaborating: host.collaborating?.() ?? false,
    forcesTracking: host.forcesTracking?.() ?? false,
    author: host.reviewAuthor?.() ?? "Author",
    revisionIds: host.revisionIds?.()
  });
  function selected(state, entries) {
    let index = state.selection.$from.index(0);
    return outlineKey.getState(state)?.visible[index] ? entries[index] : void 0;
  }
  function sync(view) {
    if (disposed || !view || view.isDestroyed) return;
    view !== current && (current = view, view.updateState(view.state.reconfigure({ plugins: [plugin, ...view.state.plugins] })));
    let entries = outlineKey.getState(view.state)?.entries ?? [], entry = selected(view.state, entries), available = outlineAvailability(view.state, context(view), entries, entry, collapsed);
    ribbon?.sync(level, formatting, firstLine, available, host.locale());
  }
  function show(view) {
    view.dispatch(view.state.tr.setMeta(outlineKey, true));
  }
  function edit(view, transaction) {
    transaction && dispatchIsolatedCommand(view.state, view.dispatch, transaction.scrollIntoView()), focusView(view);
  }
  return {
    sync,
    run(action) {
      let view = current;
      if (!view || view.isDestroyed) return;
      let { state } = view, entries = outlineKey.getState(state)?.entries ?? [], entry = selected(state, entries);
      switch (action.key) {
        case "level":
          if (!Number.isInteger(action.value) || action.value < 1 || action.value > OUTLINE_BODY)
            return;
          level = action.value, collapsed.clear(), show(view);
          break;
        case "expand":
        case "collapse":
          if (!entry || entry.end <= entry.index + 1) return;
          action.key === "expand" ? collapsed.delete(entry.id) : collapsed.add(entry.id), show(view);
          break;
        case "format":
          formatting = !formatting, canvas.toggleAttribute("data-outline-plain", !formatting);
          break;
        case "firstLine":
          firstLine = !firstLine, canvas.toggleAttribute("data-outline-first-line", firstLine);
          break;
        case "up":
        case "down": {
          if (!entry) return;
          let direction = action.key === "up" ? -1 : 1;
          edit(view, outlineMoveEdit(state, context(view), entries, entry, direction));
          break;
        }
        case "promote":
        case "paragraphLevel":
        case "demote": {
          let paragraphs = outlineParagraphs(state, entries), tr = outlineLevelEdit(
            state,
            context(view),
            paragraphs,
            action.key === "paragraphLevel" ? { level: action.value } : { direction: action.key === "promote" ? -1 : 1 }
          );
          if (tr) {
            let next = indexOutline(tr.doc, host.model());
            visibleOutline(next, level, collapsed)[tr.selection.$from.index(0)] || (level = OUTLINE_BODY, collapsed.clear());
          }
          edit(view, tr);
          break;
        }
        case "close":
          return;
      }
      sync(view);
    },
    dispose() {
      disposed = true, current && !current.isDestroyed && current.updateState(
        current.state.reconfigure({
          plugins: current.state.plugins.filter((installed) => installed !== plugin)
        })
      ), canvas.removeAttribute("data-outline-plain"), canvas.removeAttribute("data-outline-first-line"), ribbon?.dispose(), style.remove();
    }
  };
}

export { mountView };
