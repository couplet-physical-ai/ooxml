import { renderStoryPreview } from './chunk-CFP6QF4N.js';
import './chunk-XVNMXENO.js';
import './chunk-JNQGRNCT.js';
import './chunk-SJPO6FLV.js';
import './chunk-FU4VYB3J.js';
import './chunk-KDY46UHK.js';
import { mountViewStyle } from './chunk-XKXWONYI.js';
import './chunk-QGWYIPRI.js';
import { translate, formatPageStatus, translateTemplate } from './chunk-Z7YCQDRB.js';
import './chunk-H5AT22L4.js';
import './chunk-XDXV6CB6.js';
import './chunk-NAKEBNZ7.js';
import './chunk-IQYJ42MR.js';
import './chunk-47WTSTKU.js';
import './chunk-XGNGEFUC.js';
import './chunk-A4IPOXYP.js';
import './chunk-ETPATENI.js';
import { PluginKey, Plugin } from 'prosemirror-state';
import { DecorationSet, Decoration } from 'prosemirror-view';

function readNoteReferences(doc) {
  let references = [];
  return doc.descendants((node, pos) => node.type.name !== "noteReference" ? true : (references.push({
    pos,
    kind: node.attrs.kind === "endnote" ? "endnote" : "footnote",
    id: String(node.attrs.id ?? ""),
    label: String(node.attrs.label ?? node.attrs.number)
  }), false)), references;
}
function findReadNote(model, reference) {
  return (reference.kind === "endnote" ? model.endnotes : model.footnotes)?.find((note) => note.id === reference.id);
}
var noteTitle = (locale, reference) => translateTemplate(
  locale,
  reference.kind === "endnote" ? "readMode.endnote" : "readMode.footnote",
  {
    number: reference.label
  }
), readNotesKey = new PluginKey("dve-read-notes");
function mountReadNotes(frame, locale, model) {
  let view, decoratedLocale, open, plugin = new Plugin({
    key: readNotesKey,
    state: {
      init: (_, state) => decorate(state.doc),
      apply: (tr, set) => tr.docChanged || tr.getMeta(readNotesKey) ? decorate(tr.doc) : set.map(tr.mapping, tr.doc)
    },
    props: { decorations: (state) => readNotesKey.getState(state) }
  });
  function decorate(doc) {
    let current = locale();
    return DecorationSet.create(
      doc,
      readNoteReferences(doc).filter((reference) => findReadNote(model(), reference)).map(
        (reference) => Decoration.node(reference.pos, reference.pos + 1, {
          tabindex: "0",
          role: "button",
          "aria-haspopup": "dialog",
          "aria-label": noteTitle(current, reference),
          "data-read-note": String(reference.pos)
        })
      )
    );
  }
  let referenceAt = (target) => {
    let element = target instanceof Element ? target.closest("[data-read-note]") : null;
    if (!view || !element || !view.dom.contains(element)) return;
    let pos = Number(element.dataset.readNote);
    return readNoteReferences(view.state.doc).find((reference) => reference.pos === pos);
  }, referenceElement = (reference) => {
    let node = view?.nodeDOM(reference.pos);
    return node instanceof HTMLElement ? node : void 0;
  };
  function close(returnFocus) {
    if (!open) return;
    let { reference, callout } = open;
    open = void 0, callout.remove(), returnFocus && referenceElement(reference)?.focus({ preventScroll: true });
  }
  function show(reference) {
    let note = findReadNote(model(), reference);
    if (!note) return;
    close(false);
    let doc = frame.ownerDocument, callout = doc.createElement("div");
    callout.className = "dve-reader-note", callout.setAttribute("role", "dialog");
    let title = doc.createElement("div");
    title.className = "dve-reader-note-title", title.id = `dve-reader-note-${reference.kind}-${reference.id}`, title.textContent = noteTitle(locale(), reference), callout.setAttribute("aria-labelledby", title.id);
    let body = doc.createElement("div");
    body.className = "dve-reader-note-body", body.append(renderStoryPreview(note.blocks, model()));
    let back = doc.createElement("button");
    back.type = "button", back.className = "dve-reader-note-back", back.textContent = translate(locale(), "readMode.backToText"), back.addEventListener("click", () => close(true)), callout.append(title, body, back), callout.addEventListener("keydown", (event) => {
      event.key === "Escape" && (event.preventDefault(), event.stopPropagation(), close(true));
    }), callout.addEventListener("focusout", (event) => {
      let next = event.relatedTarget;
      next instanceof globalThis.Node && !callout.contains(next) && close(false);
    }), frame.append(callout), open = { reference, callout }, place(callout, referenceElement(reference)), back.focus({ preventScroll: true });
  }
  function place(callout, anchor) {
    let win = frame.ownerDocument.defaultView, rect = anchor?.getBoundingClientRect();
    if (!rect || !win) return;
    let width = Math.min(360, win.innerWidth - 32);
    callout.style.width = `${width}px`, callout.style.left = `${Math.max(16, Math.min(rect.left - width / 2, win.innerWidth - width - 16))}px`;
    let below = rect.bottom + 8, height = callout.offsetHeight;
    callout.style.top = `${below + height > win.innerHeight - 16 ? Math.max(16, rect.top - height - 8) : below}px`;
  }
  let click = (event) => {
    let reference = referenceAt(event.target);
    reference ? (event.preventDefault(), show(reference)) : open && !open.callout.contains(event.target) && close(false);
  };
  return frame.addEventListener("click", click), {
    /** Closes an open callout and returns to its reference; true when one was open. */
    escape() {
      return open ? (close(true), true) : false;
    },
    /** Handles Enter and Space on a focused reference before Read Mode pages with Space. */
    keydown(event) {
      if (event.key !== "Enter" && event.key !== " ") return false;
      let reference = referenceAt(event.target);
      return reference ? (event.preventDefault(), event.stopPropagation(), show(reference), true) : false;
    },
    sync(next) {
      next !== view ? (uninstall(), view = next && !next.isDestroyed ? next : void 0, view && (decoratedLocale = locale(), view.updateState(view.state.reconfigure({ plugins: [plugin, ...view.state.plugins] })))) : view && decoratedLocale !== locale() && (decoratedLocale = locale(), view.dispatch(view.state.tr.setMeta(readNotesKey, true).setMeta("addToHistory", false)));
    },
    dispose() {
      close(false), frame.removeEventListener("click", click), uninstall(), view = void 0;
    }
  };
  function uninstall() {
    view && !view.isDestroyed && view.updateState(
      view.state.reconfigure({
        plugins: view.state.plugins.filter((installed) => installed !== plugin)
      })
    );
  }
}

// raw-css:src/docx/styles/view-read.css?raw
var view_read_default = `.dve-frame:has([data-document-view='read'])
	> :is(.dve-ribbon, .dve-titlebar, [data-quick-access-row], .dve-status, .dve-search-panel),
.dve-frame:has([data-document-view='read']) > .dve-body > :not(.dve-canvas),
[data-document-view='read'] > :not(.dve-paper) {
	display: none !important;
}
.dve-canvas[data-document-view='read'] {
	container-type: inline-size;
	display: flex;
	justify-content: center;
	padding: clamp(12px, 3vw, 36px);
	overflow: hidden;
}
[data-document-view='read'] > .dve-paper {
	flex: none;
	/* Keep the column flow bounded by the viewport, including on narrow screens. */
	align-self: stretch;
	width: min(100%, 72rem) !important;
	min-width: 0;
	min-height: 0 !important;
	padding: 0 !important;
	column-count: auto !important;
	overflow: auto hidden;
	scrollbar-width: none;
	zoom: 1;
	direction: ltr;
	box-shadow: none;
}
[data-document-view='read'] .ProseMirror {
	box-sizing: border-box;
	height: 100%;
	padding-block: 0.75rem;
	column-count: 1;
	column-gap: 32px;
	column-fill: auto;
	/* The page offsets and column order share a left-to-right scroll coordinate. */
	direction: ltr;
	overflow-wrap: anywhere;
}
@container (min-width: 680px) {
	[data-document-view='read'] .ProseMirror {
		column-count: 2;
		column-fill: balance;
	}
}
[data-document-view='read'] .dve-break-marker,
[data-document-view='read'] .dve-section-end::after {
	display: none !important;
}
.dve-reader-page-extent {
	position: absolute;
	inset: 0 auto auto 0;
	height: 0;
	pointer-events: none;
}
.dve-reader-controls {
	display: flex;
	flex-wrap: wrap;
	align-items: center;
	justify-content: center;
	gap: 0.5rem;
	padding: 0.5rem;
}
.dve-reader-controls button {
	padding: 0.25rem 0.6rem;
	font: inherit;
	color: var(--ink);
	background: var(--surface);
	border: 1px solid var(--line);
	border-radius: 4px;
}
.dve-reader-controls button[aria-disabled='true'] {
	opacity: 0.65;
}
[data-document-view='read'] [data-read-note] {
	cursor: pointer;
	border-radius: 2px;
}
[data-document-view='read'] [data-read-note]:focus-visible {
	outline: 2px solid var(--word);
	outline-offset: 1px;
}
.dve-reader-note {
	position: fixed;
	z-index: 20;
	box-sizing: border-box;
	display: flex;
	flex-direction: column;
	gap: 0.5rem;
	max-height: min(50vh, 24rem);
	padding: 0.75rem;
	color: var(--ink);
	background: var(--surface);
	border: 1px solid var(--line);
	border-radius: 6px;
	box-shadow: 0 4px 16px rgb(0 0 0 / 18%);
}
.dve-reader-note-title {
	font-weight: 600;
}
.dve-reader-note-body {
	overflow: auto;
	min-height: 0;
}
.dve-reader-note-back {
	align-self: flex-end;
	padding: 0.25rem 0.6rem;
	font: inherit;
	color: var(--ink);
	background: var(--surface);
	border: 1px solid var(--line);
	border-radius: 4px;
}
`;

// src/docx/view-read.ts
function mountView(host) {
  let { canvas, paper, frame } = host, style = mountViewStyle(host, view_read_default), bar = document.createElement("div");
  bar.className = "dve-reader-controls", bar.setAttribute("role", "group");
  let button = (key, action) => {
    let el = document.createElement("button");
    return el.type = "button", el.dataset.label = key, el.addEventListener("click", action), el;
  }, indicator = document.createElement("span");
  indicator.setAttribute("role", "status");
  let previous = button("Previous page", () => turn(-1)), next = button("Next page", () => turn(1)), exit = button("Exit Read Mode", host.leave);
  bar.append(previous, indicator, next, exit), frame.append(bar);
  let extent = document.createElement("span");
  extent.className = "dve-reader-page-extent", extent.setAttribute("aria-hidden", "true"), paper.append(extent);
  let tabIndex = canvas.tabIndex;
  canvas.tabIndex = 0;
  let page = 0, lastView, lastDoc, pending = 0, initialized = false, metrics = () => {
    let flow = lastView?.dom, gap = flow && parseFloat(getComputedStyle(flow).columnGap) || 0, step = Math.max(1, paper.clientWidth + gap), overflow = (flow?.scrollWidth ?? 0) - paper.clientWidth, lastPage = Math.max(0, Math.ceil((overflow - 1) / step));
    return { step, lastPage };
  }, paint = () => {
    let { lastPage } = metrics();
    previous.setAttribute("aria-disabled", String(page === 0)), next.setAttribute("aria-disabled", String(page >= lastPage));
    let text = formatPageStatus(host.locale(), page + 1, lastPage + 1);
    indicator.textContent !== text && (indicator.textContent = text);
  };
  function goTo(target) {
    let { step, lastPage } = metrics();
    page = Math.max(0, Math.min(lastPage, target)), extent.style.width = `${paper.clientWidth + lastPage * step}px`, paper.scrollLeft = page * step, paint();
  }
  function turn(direction) {
    goTo(page + direction);
  }
  function measure() {
    pending || (pending = requestAnimationFrame(() => {
      if (pending = 0, !initialized && lastView) {
        initialized = true;
        let { node } = lastView.domAtPos(lastView.state.selection.head), left = ((node instanceof HTMLElement ? node : node.parentElement)?.getBoundingClientRect().left ?? 0) - paper.getBoundingClientRect().left + paper.scrollLeft;
        page = Math.floor(left / metrics().step);
      }
      goTo(page);
    }));
  }
  let observer = typeof ResizeObserver > "u" ? void 0 : new ResizeObserver(measure);
  observer?.observe(paper);
  let scroll = () => {
    let { step, lastPage } = metrics();
    page = Math.min(lastPage, Math.round(paper.scrollLeft / step)), paint();
  }, notes = mountReadNotes(
    frame,
    () => host.locale(),
    () => host.model()
  ), keys = (event) => {
    if (event.defaultPrevented || event.altKey || event.ctrlKey || event.metaKey || notes.keydown(event)) return;
    let path = event.composedPath(), pagingButton = path.find((target) => target === previous || target === next);
    if (!(pagingButton && !["ArrowLeft", "ArrowRight", "PageUp", "PageDown"].includes(event.key)) && !path.some(
      (target) => target instanceof HTMLElement && target !== pagingButton && (target.isContentEditable || target.matches(
        'input, textarea, select, button, dialog, [role="dialog"], office-ui-dialog'
      ))
    )) {
      switch (event.key) {
        case "ArrowLeft":
          turn(-1);
          break;
        case "ArrowRight":
          turn(1);
          break;
        case "PageUp":
        case "Backspace":
          turn(-1);
          break;
        case "PageDown":
          turn(1);
          break;
        case " ":
          turn(event.shiftKey ? -1 : 1);
          break;
        case "Home":
          goTo(0);
          break;
        case "End":
          goTo(metrics().lastPage);
          break;
        default:
          return;
      }
      event.preventDefault(), event.stopPropagation();
    }
  };
  return paper.addEventListener("scroll", scroll, { passive: true }), frame.addEventListener("keydown", keys, true), {
    escape: () => notes.escape(),
    sync(view) {
      notes.sync(view), bar.setAttribute("aria-label", translate(host.locale(), "Read Mode")), previous.textContent = translate(host.locale(), "Previous page"), next.textContent = translate(host.locale(), "Next page"), exit.textContent = translate(host.locale(), "Exit Read Mode"), (view !== lastView || view?.state.doc !== lastDoc) && (lastView = view, lastDoc = view?.state.doc, measure()), paint();
    },
    dispose() {
      notes.dispose(), observer?.disconnect(), pending && cancelAnimationFrame(pending), paper.removeEventListener("scroll", scroll), frame.removeEventListener("keydown", keys, true), paper.scrollLeft = 0, canvas.tabIndex = tabIndex, extent.remove(), bar.remove(), style.remove();
    }
  };
}

export { mountView };
