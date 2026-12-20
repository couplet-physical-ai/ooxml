import { selectionPaneFrame } from './chunk-HUY2X63O.js';
import { focusView } from './chunk-PZBPXGA7.js';
import { drawingPositions, selectDrawing, isArrangeDrawing } from './chunk-3LT6TJYK.js';
import { floatOrigin } from './chunk-2AZB2GWX.js';
import { selectedGroupMember, tablePropertiesContext, editSelectedMember } from './chunk-IGOO5A6Z.js';
import './chunk-OWNZK2S2.js';
import { parsePlacement, shapeSpecOf, isDrawingWrap, saveDrawingWrap, isFloat, countsAsFloat, boxOf, floatAtPosition } from './chunk-SSC5GBMW.js';
import './chunk-QGWYIPRI.js';
import { createDialogShell, onDialogDismiss, dialogActions, localizeDialog, setDialogOpen } from './chunk-3KBFP3ZH.js';
import { numberInput, dialogButton, labelled } from './chunk-YWXTCBDD.js';
import { translate, translateTemplate } from './chunk-Z7YCQDRB.js';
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
import { groupMemberTransform, setDrawingWrap, drawingPosition, drawingWrapOf, drawingMovement, rotateDrawing, alignDrawingToPage, drawingBounds, distributeDrawingBoxes, alignDrawingBox, placeDrawingBox, drawingStackOrder, ungroupDrawingShapes, groupDrawingShapes } from 'ooxml-core/docx';
import { wordYjsPluginKey } from 'ooxml-core/docx/ui';
import { closeHistory } from 'prosemirror-history';
import { NodeSelection } from 'prosemirror-state';
import { Fragment } from 'prosemirror-model';

// src/docx/arrange-geometry.ts
function drawingGeometry(core, view, pos) {
  if (core.pages.viewMode !== "print" || view !== core.view) return;
  let node = view.state.doc.nodeAt(pos), $pos = view.state.doc.resolve(pos);
  if (!node || $pos.depth === 0 || !isFloat(node)) return;
  let page = core.model.page, margins = {
    x: page.marginLeft,
    y: page.marginTop,
    width: page.width - page.marginLeft - page.marginRight,
    height: page.height - page.marginTop - page.marginBottom
  }, pageBox = { x: 0, y: 0, width: page.width, height: page.height }, pages = core.shell.printLayout?.element, id = CSS.escape(String($pos.parent.attrs.id)), index = 0;
  $pos.parent.forEach((child, offset) => {
    $pos.start() + offset < pos && countsAsFloat(child) && index++;
  });
  let rendered = pages?.querySelector(
    `.dve-print-float[data-block-id="${id}"][data-float-index="${index}"]`
  ), sheet = rendered?.closest(".dve-print-page");
  if (!rendered || !sheet) return;
  let line = sheet.querySelector(`.dve-print-line[data-block-id="${id}"]`), scale = sheet.offsetHeight && sheet.getBoundingClientRect().height / sheet.offsetHeight || 1, paragraphY = line ? (line.getBoundingClientRect().top - sheet.getBoundingClientRect().top) / scale : Number(rendered.dataset.originY), origins = { x: Number(rendered.dataset.originX), y: Number(rendered.dataset.originY) };
  return { box: boxOf(rendered), origins, paragraphY, margins, pageBox, sheet };
}
function storyDrawings(view) {
  let drawings = [];
  return view.state.doc.descendants((node, pos) => {
    if (!isArrangeDrawing(node)) return true;
    let placement = parsePlacement(node.attrs.placement);
    return drawings.push({
      pos,
      title: String(node.attrs.drawingName || node.attrs.title || node.attrs.altText || ""),
      height: placement?.relativeHeight ?? 251658240 + drawings.length,
      behind: !!placement?.behindText
    }), false;
  }), drawings;
}
var panes = /* @__PURE__ */ new WeakMap();
function revealDrawing(core, view, pos) {
  if (core.pages.viewMode !== "print" || view !== core.view) {
    let node = view.nodeDOM(pos);
    node instanceof Element && node.scrollIntoView?.({ block: "nearest", inline: "nearest" });
    return;
  }
  let float = floatAtPosition(view.state.doc, pos);
  if (float) {
    core.shell.printLayout?.revealDrawing({ ...float, kind: "float" });
    return;
  }
  let { parent, parentOffset } = view.state.doc.resolve(pos);
  parent.type.name === "paragraph" && core.shell.printLayout?.revealDrawing({
    blockId: String(parent.attrs.id),
    kind: "inline",
    offset: parentOffset
  });
}
function toggleArrangePane(core, view) {
  let pane = panes.get(core);
  if (pane) return pane(view);
  let dock = core.shell.canvas?.parentElement;
  if (!dock) return;
  let target = view, frame = selectionPaneFrame(dock.ownerDocument, () => {
    target.isDestroyed || focusView(target);
  }), { element, heading, close, list, hide } = frame;
  element.className = "dve-selection-pane";
  for (let type of ["keydown", "keypress", "keyup"])
    element.addEventListener(type, (event) => event.stopPropagation());
  dock.append(element);
  let lastDoc, drawings = [], signature = "", pending;
  function refresh() {
    if (element.hidden || !element.isConnected) return;
    let live = core.targetView();
    if (!live || live.isDestroyed) return hide();
    target = live, live.state.doc !== lastDoc && (lastDoc = live.state.doc, drawings = storyDrawings(live));
    let selected = drawingPositions(live.state), next = JSON.stringify([core.locale, drawings]);
    if (signature === next) {
      for (let button of list.querySelectorAll(
        "button[data-drawing-position]"
      ))
        button.setAttribute(
          "aria-pressed",
          String(selected.includes(Number(button.dataset.drawingPosition)))
        );
      return;
    }
    signature = next;
    let title = translate(core.locale, "Selection Pane");
    heading.textContent = title, element.setAttribute("aria-label", title), close.setAttribute("aria-label", translate(core.locale, "Close"));
    let focused = core.element.shadowRoot?.activeElement, active = focused instanceof HTMLElement ? focused.dataset.drawingPosition : void 0;
    list.replaceChildren(
      ...drawings.slice(0, 1e3).sort((a, b) => Number(a.behind) - Number(b.behind) || b.height - a.height).map(({ pos, title: title2 }, index) => {
        let row = element.ownerDocument.createElement("li"), button = element.ownerDocument.createElement("button");
        button.type = "button", button.dataset.drawingPosition = String(pos), button.textContent = title2 || translateTemplate(core.locale, "Drawing {number}", { number: index + 1 }), button.setAttribute("aria-pressed", String(selected.includes(pos))), button.addEventListener("click", (event) => {
          if (live !== core.targetView() || (refresh(), !button.isConnected)) return;
          let multiple = event.ctrlKey || event.metaKey || event.shiftKey;
          selectDrawing(live, pos, multiple), revealDrawing(core, live, pos), refresh();
        });
        let rename = () => {
          if (live !== core.targetView() || !live.editable || core.readOnly) return;
          let node = live.state.doc.nodeAt(pos);
          if (!isArrangeDrawing(node) || !button.isConnected) return;
          let input = element.ownerDocument.createElement("input");
          input.type = "text", input.dataset.drawingPosition = String(pos), input.setAttribute("aria-label", translate(core.locale, "Drawing name")), input.value = button.textContent ?? "", input.maxLength = 255;
          let editing = true, finish = (save, returnFocus) => {
            if (!editing || !input.isConnected) return;
            editing = false, button.hidden = false, returnFocus && button.focus({ preventScroll: true }), input.remove();
            let name = input.value.trim();
            if (save && name && name !== button.textContent && live === core.targetView() && live.editable && !core.readOnly && live.state.doc.nodeAt(pos) === node) {
              let history = wordYjsPluginKey.getState(live.state);
              history?.stopCapturing(), live.dispatch(
                closeHistory(live.state.tr.setNodeAttribute(pos, "drawingName", name))
              ), history?.stopCapturing(), refresh();
            }
          };
          input.addEventListener("blur", () => finish(true, false)), input.addEventListener("keydown", (event) => {
            if (event.isComposing) {
              event.stopPropagation();
              return;
            }
            event.key !== "Enter" && event.key !== "Escape" || (event.preventDefault(), event.stopPropagation(), finish(event.key === "Enter", true));
          }), button.after(input), button.hidden = true, input.focus(), input.select();
        };
        return button.addEventListener("dblclick", rename), button.addEventListener("keydown", (event) => {
          event.key === "F2" && (event.preventDefault(), rename());
        }), row.append(button), row;
      })
    ), active !== void 0 && list.querySelector(`[data-drawing-position="${active}"]`)?.focus();
  }
  core.element.addEventListener("editor-state-change", () => {
    element.hidden || !element.isConnected || (clearTimeout(pending), pending = setTimeout(refresh, 120));
  });
  let toggle = (next) => {
    if (!element.hidden) return hide();
    target = next, element.hidden = false, refresh(), close.focus();
  };
  panes.set(core, toggle), toggle(view);
}

// src/docx/arrange-dialog.ts
function arrangementDialog(core, view, pos, kind, value, apply) {
  let root = core.element.shadowRoot;
  if (!root || root.querySelector(".dve-arrange-dialog")) return;
  let dialog = createDialogShell(
    kind === "alt" ? "Alt Text" : "More Rotation Options",
    "dve-format-dialog dve-arrange-dialog"
  ), input = kind === "alt" ? document.createElement("textarea") : numberInput(-360, 360, 1);
  input instanceof HTMLTextAreaElement ? (input.rows = 5, input.maxLength = 4e3) : (input.required = true, input.step = "any"), input.value = value;
  let cancel = dialogButton("Cancel"), ok = dialogButton("OK", true), model = view.state.doc, close = () => {
    setDialogOpen(dialog, false), dialog.remove();
  };
  cancel.addEventListener("click", close), onDialogDismiss(dialog, close), ok.addEventListener("click", () => {
    input.reportValidity() && (!view.isDestroyed && view.editable && core.targetView() === view && view.state.doc === model && view.state.selection.from === pos && apply(input.value), close());
  }), dialog.append(
    labelled(kind === "alt" ? "Description" : "Rotation (degrees)", input),
    dialogActions(cancel, ok)
  ), root.append(dialog), localizeDialog(dialog, core.locale), setDialogOpen(dialog, true), input.focus();
}
function expandStack(tr, pos, placement, count) {
  let first = placement.relativeHeight ?? 0, shift = count - 1;
  return shift <= 0 || tr.doc.descendants((node, at) => {
    if (node.type.name !== "image") return true;
    let anchor = parsePlacement(node.attrs.placement), height = anchor?.relativeHeight ?? 0;
    return node.attrs.anchored && anchor && !!anchor.behindText == !!placement.behindText && // Equal heights paint in document order.
    (height > first || height === first && at > pos) && tr.setNodeAttribute(
      at,
      "placement",
      JSON.stringify({ ...anchor, relativeHeight: height + shift })
    ), false;
  }), first;
}
function shapeNode(node, placement, box, shape, identity) {
  return node.type.create({
    ...node.attrs,
    drawingId: identity?.id ?? null,
    drawingName: identity?.name ?? null,
    widthPx: box.width,
    heightPx: box.height,
    placement: JSON.stringify(placement),
    shape: JSON.stringify(shape),
    unsupported: "Shape"
  });
}
function groupSelectedShapes(core, view, tr, positions, pos, action) {
  let doc = view.state.doc, current = doc.nodeAt(pos);
  if (!current || current.attrs.altText || current.attrs.title) return;
  let placement = parsePlacement(current.attrs.placement), shape = shapeSpecOf(current);
  if (!placement || !shape) return;
  let geometry = drawingGeometry(core, view, pos);
  if (!geometry) return;
  if (action === "ungroup") {
    let parts = ungroupDrawingShapes(geometry.box, shape);
    if (!parts.length) return;
    let firstHeight = expandStack(tr, pos, placement, parts.length);
    tr.replaceWith(
      pos,
      pos + current.nodeSize,
      Fragment.fromArray(
        parts.map(
          ({ box, shape: shape2, identity }, index) => shapeNode(
            current,
            {
              ...placeDrawingBox(placement, box, geometry.origins),
              relativeHeight: firstHeight + index
            },
            box,
            shape2,
            identity
          )
        )
      )
    ), tr.setSelection(NodeSelection.create(tr.doc, pos));
    return;
  }
  if (action !== "group" || positions.length < 2 || positions.length > 100) return;
  let parent = doc.resolve(pos).parent, members = positions.flatMap((at) => {
    let node = doc.nodeAt(at), spec = node && shapeSpecOf(node), prior = parsePlacement(node?.attrs.placement);
    if (!node?.attrs.anchored || !spec?.editable || spec.groupChildren || spec.text?.length || !prior || node.attrs.textBoxContent || node.attrs.altText || node.attrs.title || node.marks.length || doc.resolve(at).parent !== parent)
      return [];
    let located = drawingGeometry(core, view, at);
    return located?.sheet === geometry.sheet ? [
      {
        pos: at,
        size: node.nodeSize,
        height: prior.relativeHeight ?? at,
        box: located.box,
        shape: spec
      }
    ] : [];
  });
  if (members.length !== positions.length) return;
  let group = groupDrawingShapes(members.sort((a, b) => a.height - b.height));
  if (!group) return;
  let origins = {
    ...group.box.x !== geometry.box.x || group.box.width !== geometry.box.width ? { x: geometry.origins.x } : {},
    ...group.box.y !== geometry.box.y || group.box.height !== geometry.box.height ? { y: geometry.origins.y } : {}
  };
  for (let member of members.sort((a, b) => b.pos - a.pos))
    tr.delete(member.pos, member.pos + member.size);
  let anchor = tr.mapping.map(pos);
  tr.insert(
    anchor,
    shapeNode(current, placeDrawingBox(placement, group.box, origins), group.box, group.shape)
  ), tr.setSelection(NodeSelection.create(tr.doc, anchor));
}

// src/docx/arrange-controller.ts
var targets = /* @__PURE__ */ new WeakMap(), alignments = [
  "left",
  "center",
  "right",
  "top",
  "middle",
  "bottom"
];
function isAlignment(value) {
  return alignments.some((alignment) => alignment === value);
}
function drawingImage(node) {
  if (!node || node.type.name !== "image") return;
  let placement = parsePlacement(node.attrs.placement);
  return {
    relId: String(node.attrs.relId),
    partName: String(node.attrs.partName),
    contentType: String(node.attrs.contentType),
    widthPx: Number(node.attrs.widthPx),
    heightPx: Number(node.attrs.heightPx),
    anchored: !!node.attrs.anchored,
    ...placement ? { placement } : {}
  };
}
function applyPlacement(tr, pos, placement) {
  let node = tr.doc.nodeAt(pos);
  if (!node) return;
  let anchored = !!placement, serialized = placement ? JSON.stringify(placement) : null;
  !!node.attrs.anchored !== anchored && tr.setNodeAttribute(pos, "anchored", anchored), node.attrs.placement !== serialized && tr.setNodeAttribute(pos, "placement", serialized);
}
function commit(view, tr) {
  if (!tr.docChanged) return;
  let { selection } = view.state;
  selection instanceof NodeSelection && tr.doc.nodeAt(selection.from)?.type.name === "image" && !tr.selectionSet && tr.setSelection(
    tr.selection instanceof NodeSelection ? tr.selection : NodeSelection.create(tr.doc, selection.from)
  );
  let history = wordYjsPluginKey.getState(view.state);
  history?.stopCapturing(), view.dispatch(closeHistory(tr)), history?.stopCapturing();
}
function align(core, view, tr, positions, value) {
  if (value === "page" || value === "margin" || value === "selected") {
    (value !== "selected" || positions.length >= 2) && targets.set(view, value);
    return;
  }
  let preferred = targets.get(view), target = positions.length === 1 && preferred === "selected" ? "margin" : preferred ?? (positions.length > 1 ? "selected" : "margin"), drawings = positions.map((pos) => ({
    pos,
    placement: drawingImage(view.state.doc.nodeAt(pos))?.placement
  }));
  if (!drawings.every((drawing) => drawing.placement)) return;
  if (target !== "selected" && isAlignment(value)) {
    for (let { pos, placement } of drawings)
      placement && applyPlacement(tr, pos, alignDrawingToPage(placement, target, value));
    return;
  }
  let items = drawings.flatMap(({ pos, placement }) => {
    let geometry = placement && drawingGeometry(core, view, pos);
    return placement && geometry ? [{ pos, placement, ...geometry }] : [];
  }), first = items[0];
  if (!first || items.length !== positions.length || items.some((item) => first.sheet !== item.sheet))
    return;
  let boxes = items.map(({ box }) => box), bounds = target === "page" ? first.pageBox : target === "margin" ? first.margins : drawingBounds(boxes);
  if (!bounds) return;
  (value === "x" || value === "y" ? items.length >= 3 ? distributeDrawingBoxes(boxes, bounds, value) : [] : isAlignment(value) && items.length >= 2 ? boxes.map((box) => alignDrawingBox(box, bounds, value)) : []).forEach((box, i) => {
    let item = items[i];
    if (!item) return;
    let axis = value === "x" || value === "left" || value === "center" || value === "right" ? "x" : "y";
    box[axis] !== item.box[axis] && applyPlacement(
      tr,
      item.pos,
      placeDrawingBox(item.placement, box, {
        [axis]: item.origins[axis]
      })
    );
  });
}
function order(view, tr, pos, value, placement) {
  if (value !== "forward" && value !== "backward" && value !== "first" && value !== "last") return;
  let items = storyDrawings(view).filter(
    (item) => view.state.doc.nodeAt(item.pos)?.attrs.anchored && item.behind === !!placement.behindText
  );
  drawingStackOrder(
    items.map(({ height }) => height),
    items.findIndex((item) => item.pos === pos),
    value
  )?.forEach((height, i) => {
    let item = items[i];
    if (!item) return;
    let old = parsePlacement(view.state.doc.nodeAt(item.pos)?.attrs.placement);
    old && old.relativeHeight !== height && applyPlacement(tr, item.pos, { ...old, relativeHeight: height });
  });
}
function direction(view, tr, node, pos, value) {
  if (value !== "horizontal" && value !== "clockwise" && value !== "counterclockwise") return;
  if (node?.attrs.textBoxContent) {
    let { vertical: _old, ...content } = JSON.parse(node.attrs.textBoxContent), vertical = value === "clockwise" ? "vert" : value === "counterclockwise" ? "vert270" : void 0;
    tr.setNodeAttribute(
      pos,
      "textBoxContent",
      JSON.stringify({ ...content, ...vertical ? { vertical } : {} })
    );
    return;
  }
  let textDirection = value === "clockwise" ? "tbRl" : value === "counterclockwise" ? "btLr" : "lrTb";
  for (let cell of tablePropertiesContext(view.state)?.cells ?? [])
    tr.setNodeAttribute(cell.pos, "textDirection", textDirection);
}
function rotate(view, pos, node, value) {
  let member = selectedGroupMember(view.state);
  if (member?.pos === pos) {
    editSelectedMember(view, {
      transform: rotateDrawing(groupMemberTransform(member.member), value)
    });
    return;
  }
  let shape = shapeSpecOf(node), transform = shape ?? (node.attrs.transform ? JSON.parse(node.attrs.transform) : {}), next = rotateDrawing(transform, value);
  commit(
    view,
    view.state.tr.setNodeAttribute(pos, shape ? "shape" : "transform", JSON.stringify(next))
  );
}
function runArrange(core, view, action) {
  let { key, value } = action;
  if (key === "pane") return toggleArrangePane(core, view);
  if (!view.editable || core.readOnly || core.pages.viewMode !== "print" && (key === "align" || key === "group" || key === "wrap" && (value === "move" || value === "fix")))
    return;
  let { selection, doc } = view.state, positions = drawingPositions(view.state), pos = selection.from, node = positions.length ? doc.nodeAt(pos) : null, tr = view.state.tr;
  if (key === "direction") {
    direction(view, tr, node, pos, value), commit(view, tr), focusView(view);
    return;
  }
  let image = drawingImage(node);
  if (!node || !image || node.attrs.vmlFloat && (!node.attrs.vmlPicture && (key === "alt" || key === "rotate") || value === "inline"))
    return;
  let placement = image.placement;
  if (key === "alt") {
    arrangementDialog(
      core,
      view,
      pos,
      "alt",
      String(node.attrs.altText ?? ""),
      (text) => commit(view, view.state.tr.setNodeAttribute(pos, "altText", text || null))
    );
    return;
  }
  if (key === "rotate") {
    if (value === "more") {
      let shape = shapeSpecOf(node), member = selectedGroupMember(view.state), transform = member ? groupMemberTransform(member.member) : shape ?? (node.attrs.transform ? JSON.parse(node.attrs.transform) : {});
      arrangementDialog(
        core,
        view,
        pos,
        "rotate",
        String(transform.rotation ?? 0),
        (text) => rotate(view, pos, node, Number(text))
      );
      return;
    }
    (value === "left" || value === "right" || value === "flipH" || value === "flipV") && rotate(view, pos, node, value);
  } else if ((key === "wrap" || key === "position" || key === "order") && isDrawingWrap(value))
    applyPlacement(tr, pos, setDrawingWrap(image, value, floatOrigin(view, pos)).placement);
  else if (key === "position" && /^(top|center|bottom)-(left|center|right)$/.test(value))
    applyPlacement(tr, pos, drawingPosition(image, value));
  else if (key === "wrap" && value === "default")
    saveDrawingWrap(
      view.dom.ownerDocument,
      node.attrs.shape ? "shape" : "picture",
      drawingWrapOf(image.anchored, placement)
    );
  else if (key === "wrap" && placement && (value === "move" || value === "fix")) {
    let geometry = drawingGeometry(core, view, pos);
    geometry && applyPlacement(
      tr,
      pos,
      drawingMovement(placement, value, geometry.box.y, geometry.paragraphY)
    );
  } else key === "align" ? align(core, view, tr, positions, value) : key === "order" && placement ? order(view, tr, pos, value, placement) : key === "group" && placement && groupSelectedShapes(core, view, tr, positions, pos, value);
  commit(view, tr), focusView(view);
}

export { drawingImage, runArrange };
