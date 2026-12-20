'use strict';

var chunkA5MANNJR_cjs = require('./chunk-A5MANNJR.cjs');
var chunk3RIGT7H6_cjs = require('./chunk-3RIGT7H6.cjs');
var chunkPBZWDEXQ_cjs = require('./chunk-PBZWDEXQ.cjs');
var pptx = require('ooxml-core/pptx');

// src/pptx/ai/deck-data-diff.ts
function deckDataFieldChanged(a, b) {
  return JSON.stringify(a) !== JSON.stringify(b);
}
function applyElementUpdate(el, u) {
  if (u.x !== void 0) {
    el.x = u.x;
  }
  if (u.y !== void 0) {
    el.y = u.y;
  }
  if (u.width !== void 0) {
    el.width = u.width;
  }
  if (u.height !== void 0) {
    el.height = u.height;
  }
  if (u.rotation !== void 0) {
    el.rotation = u.rotation;
  }
  if (u.opacity !== void 0) {
    el.opacity = u.opacity;
  }
  if (u.hidden !== void 0) {
    el.hidden = u.hidden;
  }
  if (u.flipHorizontal !== void 0) {
    el.flipHorizontal = u.flipHorizontal;
  }
  if (u.flipVertical !== void 0) {
    el.flipVertical = u.flipVertical;
  }
  applyTextUpdate(el, u);
  applyShapeStyleUpdate(el, u);
}
function applyTextUpdate(el, u) {
  if (!pptx.hasTextProperties(el)) {
    return;
  }
  const textEl = el;
  if (u.text !== void 0) {
    textEl.text = u.text;
    if (textEl.textSegments && textEl.textSegments.length > 0) {
      textEl.textSegments[0].text = u.text;
    } else {
      textEl.textSegments = [{ text: u.text, style: {} }];
    }
  }
  if (u.fontSize === void 0 && u.fontFamily === void 0 && u.fontColor === void 0 && u.bold === void 0 && u.italic === void 0 && u.underline === void 0 && u.align === void 0) {
    return;
  }
  const textStyle = {};
  if (u.fontSize !== void 0) {
    textStyle.fontSize = u.fontSize;
  }
  if (u.fontFamily !== void 0) {
    textStyle.fontFamily = u.fontFamily;
  }
  if (u.fontColor !== void 0) {
    textStyle.color = u.fontColor;
  }
  if (u.bold !== void 0) {
    textStyle.bold = u.bold;
  }
  if (u.italic !== void 0) {
    textStyle.italic = u.italic;
  }
  if (u.underline !== void 0) {
    textStyle.underline = u.underline;
  }
  if (u.align !== void 0) {
    textStyle.align = u.align;
  }
  textEl.textStyle = { ...textEl.textStyle, ...textStyle };
  if (textEl.textSegments) {
    textEl.textSegments = textEl.textSegments.map((seg) => chunkPBZWDEXQ_cjs.updateTextSegmentStyle(seg, textStyle));
  }
}
function applyShapeStyleUpdate(el, u) {
  if (u.fillColor === void 0 && u.strokeColor === void 0 && u.strokeWidth === void 0) {
    return;
  }
  if (!pptx.hasShapeProperties(el)) {
    return;
  }
  const holder = el;
  holder.shapeStyle ??= {};
  const style = holder.shapeStyle;
  if (u.fillColor !== void 0) {
    style.fillColor = u.fillColor;
  }
  if (u.strokeColor !== void 0) {
    style.strokeColor = u.strokeColor;
  }
  if (u.strokeWidth !== void 0) {
    style.strokeWidth = u.strokeWidth;
  }
}

// src/pptx/ai/bridge-factory.ts
var TITLE_MAX_LENGTH = 120;
function pptxAiDeckTitle(slides) {
  for (const element of slides[0]?.elements ?? []) {
    const text = "text" in element && typeof element.text === "string" ? element.text.trim() : "";
    if (text) {
      return text.slice(0, TITLE_MAX_LENGTH);
    }
  }
  return void 0;
}
function copy(list) {
  return list ? [...list] : void 0;
}
function readDeckData(port) {
  const canvas = port.getCanvasSize();
  return {
    slides: [...port.getSlides()],
    width: canvas.width,
    height: canvas.height,
    theme: port.getTheme(),
    sections: copy(port.getSections()),
    customShows: copy(port.getCustomShows?.()),
    presentationProperties: port.getPresentationProperties(),
    customProperties: copy(port.getCustomProperties()),
    coreProperties: port.getCoreProperties(),
    appProperties: port.getAppProperties(),
    viewProperties: port.getViewProperties(),
    tableStyleMap: port.getTableStyleMap(),
    tableStylesDefaultId: port.getTableStylesDefaultId(),
    tags: copy(port.getTagCollections())
  };
}
function commitDocumentProperties(port, before, after) {
  const differs = deckDataFieldChanged;
  const core = after.coreProperties ?? before.coreProperties;
  const app = after.appProperties ?? before.appProperties;
  const custom = after.customProperties ?? before.customProperties ?? [];
  const coreChanged = differs(before.coreProperties, core);
  if (!coreChanged && !differs(before.appProperties, app) && !differs(before.customProperties, custom)) {
    return false;
  }
  port.setDocumentProperties(core ?? {}, app ?? {}, custom);
  if (coreChanged && core) {
    port.onCorePropertiesChanged?.(core);
  }
  return true;
}
function commitDeckData(port, before, after, label) {
  const differs = deckDataFieldChanged;
  let changed = false;
  if (differs(before.slides, after.slides)) {
    port.updateSlides(() => after.slides, label);
    changed = true;
  }
  if (before.width !== after.width || before.height !== after.height) {
    port.setCanvasSize({ width: after.width, height: after.height });
    changed = true;
  }
  const sections = after.sections ?? before.sections ?? [];
  if (differs(before.sections, sections)) {
    port.setSections(sections);
    changed = true;
  }
  const customShows = after.customShows ?? before.customShows ?? [];
  if (port.setCustomShows && differs(before.customShows, customShows)) {
    port.setCustomShows(customShows);
    changed = true;
  }
  const presentation = after.presentationProperties ?? before.presentationProperties ?? {};
  if (differs(before.presentationProperties, presentation)) {
    port.setPresentationProperties(presentation);
    changed = true;
  }
  changed = commitDocumentProperties(port, before, after) || changed;
  if (differs(before.viewProperties, after.viewProperties)) {
    port.setViewProperties(after.viewProperties);
    changed = true;
  }
  if (differs(before.tableStyleMap, after.tableStyleMap)) {
    port.setTableStyleMap(after.tableStyleMap ?? {});
    changed = true;
  }
  if (differs(before.tableStylesDefaultId, after.tableStylesDefaultId)) {
    port.setTableStylesDefaultId(after.tableStylesDefaultId);
    changed = true;
  }
  const tags = after.tags ?? before.tags ?? [];
  if (differs(before.tags, tags)) {
    port.setTagCollections(tags);
    changed = true;
  }
  return changed;
}
function createPptxAiBridge(port) {
  const applySlidesUpdate = (updater, label) => {
    port.updateSlides((current) => updater(structuredClone([...current])), label);
  };
  const bridge = {
    getDeckMeta() {
      const slides = port.getSlides();
      const canvas = port.getCanvasSize();
      return {
        slideCount: slides.length,
        activeSlideIndex: port.getActiveSlideIndex(),
        title: port.getFileName?.() ?? pptxAiDeckTitle(slides),
        width: canvas.width,
        height: canvas.height
      };
    },
    getSlides: () => [...port.getSlides()],
    getActiveSlideIndex: () => port.getActiveSlideIndex(),
    getTheme: () => port.getTheme(),
    getHandler: () => port.getHandler() ?? void 0,
    getDeckLoad: () => port.getDeckLoad(),
    goToSlide: (index) => port.goToSlide(index),
    selectElements: (slideIndex, elementIds) => port.selectElements(slideIndex, elementIds),
    applySlidesUpdate,
    updateElement(slideIndex, elementId, updates) {
      applySlidesUpdate((slides) => {
        const element = slides[slideIndex]?.elements.find((el) => el.id === elementId);
        if (element) {
          applyElementUpdate(element, updates);
        }
        return slides;
      }, `Update element ${elementId}`);
    },
    applyTheme: (updates) => port.applyTheme(updates),
    getDeckData: () => readDeckData(port),
    applyDeckData(updater, label) {
      const before = readDeckData(port);
      const after = updater(structuredClone(before));
      if (commitDeckData(port, before, after, label)) {
        port.afterDeckUpdate?.();
      }
    }
  };
  if (port.getFocusedTargets) {
    bridge.getFocusedTargets = () => port.getFocusedTargets?.() ?? [];
  }
  if (port.notify) {
    bridge.notify = (message, level) => port.notify?.(message, level);
  }
  return bridge;
}

// src/pptx/ai/proposals-diff.ts
function elementLabel(el) {
  const text = "text" in el && typeof el.text === "string" ? el.text.trim() : "";
  const snippet2 = text ? `: "${text.slice(0, 24)}${text.length > 24 ? "..." : ""}"` : "";
  return `${el.type} ${el.id}${snippet2}`;
}
function diffElements(index, before, after, out) {
  const beforeById = new Map(before.map((e) => [e.id, e]));
  const afterById = new Map(after.map((e) => [e.id, e]));
  for (const el of after) {
    if (!beforeById.has(el.id)) {
      out.push(`Slide ${index + 1}: add ${elementLabel(el)}`);
    }
  }
  for (const el of before) {
    if (!afterById.has(el.id)) {
      out.push(`Slide ${index + 1}: remove ${elementLabel(el)}`);
    }
  }
  for (const el of after) {
    const prev = beforeById.get(el.id);
    if (prev && JSON.stringify(prev) !== JSON.stringify(el)) {
      out.push(`Slide ${index + 1}: modify ${elementLabel(el)}`);
    }
  }
}
function diffSlides(before, after) {
  const out = [];
  if (after.length > before.length) {
    out.push(`Add ${after.length - before.length} slide(s) (total ${after.length}).`);
  } else if (after.length < before.length) {
    out.push(`Remove ${before.length - after.length} slide(s) (total ${after.length}).`);
  }
  const beforeById = new Map(before.map((s) => [s.id, s]));
  const pairCount = Math.min(before.length, after.length);
  for (let i = 0; i < pairCount; i++) {
    const nextSlide = after[i];
    const prevSlide = beforeById.get(nextSlide.id) ?? before[i];
    if (!prevSlide) {
      continue;
    }
    diffElements(i, prevSlide.elements, nextSlide.elements, out);
    if ((prevSlide.notes ?? "") !== (nextSlide.notes ?? "")) {
      out.push(`Slide ${i + 1}: update speaker notes`);
    }
    if (prevSlide.backgroundColor !== nextSlide.backgroundColor) {
      out.push(`Slide ${i + 1}: change background`);
    }
  }
  if (out.length === 0) {
    out.push("No detectable changes.");
  }
  return out;
}
function humanizeDiffLine(line) {
  return line.replace(
    /\b(add|remove|modify) (\w+) [^\s:]+(: )?/gu,
    (_match, verb, type, colon) => {
      const article = verb === "add" ? "a" : "the";
      const friendlyVerb = verb === "modify" ? "update" : verb;
      return `${friendlyVerb} ${article} ${type}${colon ? " " : ""}`;
    }
  );
}
function canAcceptAllProposals(proposals) {
  return proposals.filter((proposal) => !proposal.requiresApproval && !proposal.conflict).length > 1;
}

// src/pptx/ai/deck-delta.ts
var DERIVED_KEYS = /* @__PURE__ */ new Set(["slideNumber"]);
function isRecord(value) {
  if (typeof value !== "object" || value === null) {
    return false;
  }
  const proto = Object.getPrototypeOf(value);
  return proto === Object.prototype || proto === null;
}
function isKeyed(value) {
  if (!Array.isArray(value)) {
    return false;
  }
  const ids = /* @__PURE__ */ new Set();
  for (const item of value) {
    if (!isRecord(item) || typeof item.id !== "string" || !item.id || ids.has(item.id)) {
      return false;
    }
    ids.add(item.id);
  }
  return true;
}
function bytesOf(value) {
  if (value instanceof ArrayBuffer) {
    return new Uint8Array(value);
  }
  return ArrayBuffer.isView(value) ? new Uint8Array(value.buffer, value.byteOffset, value.byteLength) : void 0;
}
function sameList(a, b) {
  return a.length === b.length && a.every((item, index) => sameValue(item, b[index]));
}
function sameValue(a, b) {
  if (Object.is(a, b)) {
    return true;
  }
  if (typeof a !== "object" || typeof b !== "object" || a === null || b === null) {
    return false;
  }
  if (Array.isArray(a) || Array.isArray(b)) {
    return Array.isArray(a) && Array.isArray(b) && sameList(a, b);
  }
  const bytes = bytesOf(a);
  if (bytes) {
    const other = bytesOf(b);
    return !!other && other.length === bytes.length && bytes.every((v, i) => v === other[i]);
  }
  if (a instanceof Date || b instanceof Date) {
    return a instanceof Date && b instanceof Date && a.getTime() === b.getTime();
  }
  if (a instanceof Map && b instanceof Map || a instanceof Set && b instanceof Set) {
    return sameList([...a], [...b]);
  }
  if (!isRecord(a) || !isRecord(b)) {
    return false;
  }
  const keys = /* @__PURE__ */ new Set([...Object.keys(a), ...Object.keys(b)]);
  return [...keys].every((key) => DERIVED_KEYS.has(key) || sameValue(a[key], b[key]));
}
function diffCollection(a, b, path, out) {
  const before = new Map(a.map((item) => [item.id, item]));
  const after = new Set(b.map((item) => item.id));
  for (const item of a) {
    if (!after.has(item.id)) {
      out.push({ kind: "remove", path, item });
    }
  }
  const keptBefore = a.filter((item) => after.has(item.id)).map((item) => item.id);
  const keptAfter = b.filter((item) => before.has(item.id)).map((item) => item.id);
  if (!sameList(keptBefore, keptAfter)) {
    out.push({ kind: "order", path, before: keptBefore, after: keptAfter });
  }
  const lastKept = b.reduce((last, item, index) => before.has(item.id) ? index : last, -1);
  b.forEach((item, index) => {
    const previous = before.get(item.id);
    if (previous) {
      diff(previous, item, [...path, { id: item.id }], out);
    } else {
      const afterId = b[index - 1]?.id ?? null;
      out.push({ kind: "insert", path, item, afterId, atEnd: index > lastKept });
    }
  });
}
function diff(a, b, path, out) {
  if (isRecord(a) && isRecord(b)) {
    for (const key of /* @__PURE__ */ new Set([...Object.keys(a), ...Object.keys(b)])) {
      if (!DERIVED_KEYS.has(key)) {
        diff(a[key], b[key], [...path, key], out);
      }
    }
  } else if (isKeyed(a) && isKeyed(b) && a.length + b.length > 0) {
    diffCollection(a, b, path, out);
  } else if (!sameValue(a, b)) {
    out.push({ kind: "set", path, before: a, after: b });
  }
}
function diffDeck(before, after) {
  const out = [];
  diff(before, after, [], out);
  return out;
}
var MISSING = /* @__PURE__ */ Symbol("missing");
function read(root, path) {
  let node = root;
  for (const step of path) {
    if (typeof step === "string") {
      if (!isRecord(node)) {
        return MISSING;
      }
      node = node[step];
    } else {
      node = Array.isArray(node) ? node.find((item) => isRecord(item) && item.id === step.id) ?? MISSING : MISSING;
    }
    if (node === MISSING) {
      return MISSING;
    }
  }
  return node;
}
function describeDeckPath(path) {
  return path.map((step) => typeof step === "string" ? step : step.id).join("/");
}
function conflictOf(change, root) {
  if (change.kind === "set") {
    const current2 = read(root, change.path);
    return current2 === MISSING || !sameValue(current2, change.before) && !sameValue(current2, change.after);
  }
  const list = read(root, change.path);
  if (!isKeyed(list)) {
    return true;
  }
  if (change.kind === "order") {
    const present = new Set(list.map((item) => item.id));
    const moved2 = new Set(change.before);
    return !sameList(
      list.filter((item) => moved2.has(item.id)).map((item) => item.id),
      change.before.filter((id) => present.has(id))
    );
  }
  const current = list.find((item) => item.id === change.item.id);
  return current !== void 0 && !sameValue(current, change.item);
}
function findDeckConflict(changes, root) {
  return changes.find((change) => conflictOf(change, root));
}
function insertItem(list, change) {
  if (list.some((item) => item.id === change.item.id)) {
    return;
  }
  const anchor = list.findIndex((item) => item.id === change.afterId);
  if (change.atEnd || change.afterId !== null && anchor < 0) {
    list.push(change.item);
  } else {
    list.splice(anchor + 1, 0, change.item);
  }
}
function reorder(list, ids) {
  const moved2 = new Set(ids);
  const byId = new Map(list.map((item) => [item.id, item]));
  const queue = ids.flatMap((id) => byId.get(id) ?? []);
  list.forEach((item, index) => {
    if (moved2.has(item.id)) {
      list[index] = queue.shift();
    }
  });
}
function applyChange(change, root) {
  if (change.kind === "set") {
    const parent = read(root, change.path.slice(0, -1));
    const key = change.path.at(-1);
    if (isRecord(parent) && typeof key === "string") {
      if (change.after === void 0) {
        delete parent[key];
      } else {
        parent[key] = change.after;
      }
    }
    return;
  }
  const list = read(root, change.path);
  if (change.kind === "insert") {
    insertItem(list, change);
  } else if (change.kind === "order") {
    reorder(list, change.after);
  } else {
    const index = list.findIndex((item) => item.id === change.item.id);
    if (index >= 0) {
      list.splice(index, 1);
    }
  }
}
function applyDeckChanges(changes, root) {
  for (const change of changes) {
    applyChange(structuredClone(change), root);
  }
  const slides = root.slides;
  const moved2 = changes.some(
    (c) => c.kind !== "set" && c.path.length === 1 && c.path[0] === "slides"
  );
  if (moved2 && slides) {
    slides.forEach((slide, index) => {
      slide.slideNumber = index + 1;
    });
  }
}

// src/pptx/ai/proposals.ts
var counter = 0;
function nextId() {
  counter += 1;
  return `proposal-${Date.now().toString(36)}-${counter}`;
}
function readLiveDeck(bridge) {
  const meta = bridge.getDeckMeta();
  const deck = bridge.getDeckData?.();
  return {
    ...deck,
    slides: bridge.getSlides(),
    theme: bridge.getTheme() ?? deck?.theme,
    width: meta.width,
    height: meta.height
  };
}
function scope(deck, commit) {
  if (commit === "slides") {
    return { slides: deck.slides };
  }
  return commit === "theme" ? { theme: deck.theme } : deck;
}
function changedThemeParts(theme, changes) {
  if (changes.some((change) => change.path.length < 2)) {
    return theme;
  }
  const parts = new Set(changes.map((change) => change.path[1]));
  return Object.fromEntries(Object.entries(theme).filter(([key]) => parts.has(key)));
}
var MAX_SUMMARY_LINES = 6;
function summarize(write, changes) {
  if (write.commit === "slides") {
    return diffSlides(write.before.slides, write.after.slides);
  }
  const lines = changes.flatMap(
    (change) => change.kind === "set" ? [`Set ${describeDeckPath(change.path)} to ${JSON.stringify(change.after) ?? "nothing"}`] : []
  );
  const shown = lines.slice(0, MAX_SUMMARY_LINES).map((line) => line.slice(0, 120));
  return shown.length > 0 ? shown : [write.label];
}
var stagingByBridge = /* @__PURE__ */ new WeakMap();
function stagingOf(bridge) {
  let staging = stagingByBridge.get(bridge);
  if (!staging) {
    staging = { load: bridge.getDeckLoad(), proposals: /* @__PURE__ */ new Map(), dropped: false };
    stagingByBridge.set(bridge, staging);
  }
  return staging;
}
var ProposalStore = class {
  constructor(bridge, animator) {
    this.bridge = bridge;
    this.animator = animator;
    this.staging = stagingOf(bridge);
  }
  bridge;
  animator;
  staging;
  /** The proposals staged on the open deck; an earlier load's are dropped first. */
  get proposals() {
    const staging = this.staging;
    const load = this.bridge.getDeckLoad();
    if (load !== staging.load) {
      staging.load = load;
      staging.dropped = staging.proposals.size > 0;
      staging.proposals.clear();
    }
    return staging.proposals;
  }
  /**
   * Whether loading another presentation (or joining a room that replaced the
   * slides) dropped staged proposals. It stays set until a proposal is staged
   * or the store is cleared, so a panel can show why its list emptied.
   */
  get discarded() {
    return this.proposals.size === 0 && this.staging.dropped;
  }
  /** Stage a computed write without touching the deck. */
  propose(write) {
    const changes = diffDeck(scope(write.before, write.commit), scope(write.after, write.commit));
    const proposal = {
      id: nextId(),
      label: write.label,
      summary: summarize(write, changes),
      createdAt: Date.now(),
      requiresApproval: write.requiresApproval,
      commit: write.commit,
      changes
    };
    this.proposals.set(proposal.id, proposal);
    this.staging.dropped = false;
    return proposal;
  }
  /** Stage a slides updater, computing its effect on a copy of the current slides. */
  stage(label, updater, options = {}) {
    const slides = this.bridge.getSlides();
    return this.propose({
      label,
      commit: "slides",
      before: { slides },
      after: { slides: updater(structuredClone(slides)) },
      requiresApproval: options.requiresApproval ?? false
    });
  }
  replaySlides(slides, changes) {
    const root = { slides };
    applyDeckChanges(changes, root);
    return root.slides;
  }
  /** Replay a proposal on the current deck. Returns the conflict when it no longer fits. */
  commit(p) {
    const conflict = findDeckConflict(p.changes, scope(readLiveDeck(this.bridge), p.commit));
    if (conflict) {
      return `${describeDeckPath(conflict.path)} changed after this was proposed.`;
    }
    if (p.commit === "slides") {
      const before = this.bridge.getSlides();
      const after = this.animator ? this.replaySlides(structuredClone(before), p.changes) : null;
      this.bridge.applySlidesUpdate((slides) => this.replaySlides(slides, p.changes), p.label);
      if (after) {
        this.animator?.publish(before, after);
      }
    } else if (p.commit === "theme") {
      const root = { theme: structuredClone(this.bridge.getTheme() ?? {}) };
      applyDeckChanges(p.changes, root);
      this.bridge.applyTheme(changedThemeParts(root.theme, p.changes));
    } else {
      if (!this.bridge.applyDeckData) {
        return "This viewer cannot apply presentation-level changes.";
      }
      this.bridge.applyDeckData((deck) => {
        applyDeckChanges(p.changes, deck);
        return deck;
      }, p.label);
    }
    return void 0;
  }
  settle(p) {
    const conflict = this.commit(p);
    if (conflict) {
      p.conflict = conflict;
      return false;
    }
    this.proposals.delete(p.id);
    return true;
  }
  ordered() {
    return [...this.proposals.values()].sort((a, b) => a.createdAt - b.createdAt);
  }
  /** List staged proposals (oldest first), without their recorded changes. */
  list() {
    return this.ordered().map(({ commit: _commit, changes: _changes, ...view }) => view);
  }
  /** Number of staged proposals. */
  get size() {
    return this.proposals.size;
  }
  /** Look up one proposal's serialisable view. */
  get(id) {
    return this.list().find((view) => view.id === id);
  }
  /**
   * Replay a staged proposal on the live deck as a single history entry and
   * remove it. Returns `false` when the id is unknown or the proposal conflicts;
   * a conflicting proposal stays listed with its `conflict` set.
   */
  apply(id) {
    const p = this.proposals.get(id);
    return p ? this.settle(p) : false;
  }
  /** Drop a staged proposal without applying it. */
  revert(id) {
    return this.proposals.delete(id);
  }
  /**
   * Apply staged proposals in staged order, each as its own history entry.
   * Proposals that need individual approval stay pending, and so do conflicts.
   * Returns the number applied.
   */
  acceptAll() {
    let applied = 0;
    for (const proposal of this.ordered()) {
      if (!proposal.requiresApproval && this.settle(proposal)) {
        applied += 1;
      }
    }
    return applied;
  }
  /** Drop all staged proposals without applying them. */
  clear() {
    this.proposals.clear();
    this.staging.dropped = false;
  }
};

// src/pptx/ai/bridge-contract.ts
var ACCENT_1 = "A11111";
var ACCENT_2 = "A22222";
var HEADING_FONT = "Bridge Contract Heading";
var TITLE = "Bridge contract title";
var AUTHOR = "Bridge contract author";
var X = 1111;
var Y = 2222;
function colorOf(theme, key) {
  return String(theme?.colorScheme?.[key] ?? "").replace(/^#/u, "").toUpperCase();
}
function firstElement(deck) {
  return deck.slides[0]?.elements[0];
}
function checkPptxAiBridgeReadsItsWrites(bridge) {
  const failures = [];
  const check = (what, passed) => {
    if (!passed) {
      failures.push(what);
    }
  };
  const load = bridge.getDeckLoad();
  const moveFirstElement = (patch, label) => {
    bridge.applySlidesUpdate((slides) => {
      const element = slides[0]?.elements[0];
      if (element) {
        Object.assign(element, patch);
      }
      return slides;
    }, label);
  };
  moveFirstElement({ x: X }, "Bridge contract: first slide write");
  check("getSlides after a slide write", firstElement({ slides: bridge.getSlides() })?.x === X);
  moveFirstElement({ y: Y }, "Bridge contract: second slide write");
  const moved2 = firstElement({ slides: bridge.getSlides() });
  check("a second slide write keeps the first", moved2?.x === X && moved2?.y === Y);
  check("the whole-deck read after a slide write", firstElement(readLiveDeck(bridge))?.y === Y);
  const scheme = (accent, value) => ({
    colorScheme: {
      ...bridge.getTheme()?.colorScheme,
      [accent]: `#${value}`
    }
  });
  bridge.applyTheme(scheme("accent1", ACCENT_1));
  check("getTheme after a colour write", colorOf(bridge.getTheme(), "accent1") === ACCENT_1);
  bridge.applyTheme(scheme("accent2", ACCENT_2));
  check(
    "a second colour write keeps the first",
    colorOf(bridge.getTheme(), "accent1") === ACCENT_1 && colorOf(bridge.getTheme(), "accent2") === ACCENT_2
  );
  const fontScheme = bridge.getTheme()?.fontScheme;
  bridge.applyTheme({
    fontScheme: {
      ...fontScheme,
      majorFont: { ...fontScheme?.majorFont, latin: HEADING_FONT }
    }
  });
  check(
    "getTheme after a font write",
    bridge.getTheme()?.fontScheme?.majorFont?.latin === HEADING_FONT
  );
  check("a font write keeps the colours", colorOf(bridge.getTheme(), "accent2") === ACCENT_2);
  const setCore = (patch) => {
    bridge.applyDeckData?.((deck) => {
      deck.coreProperties = { ...deck.coreProperties, ...patch };
      return deck;
    }, "Bridge contract: properties");
  };
  setCore({ title: TITLE });
  check(
    "getDeckData after a property write",
    bridge.getDeckData?.()?.coreProperties?.title === TITLE
  );
  setCore({ creator: AUTHOR });
  const core = bridge.getDeckData?.()?.coreProperties;
  check(
    "a second property write keeps the first",
    core?.title === TITLE && core?.creator === AUTHOR
  );
  check("the deck load after writes", bridge.getDeckLoad() === load);
  return failures;
}

// src/pptx/ai/focus-targets.ts
function computeFocusTargets(input) {
  const { activeSlideIndex, selectedElementIds, selectedElementId } = input;
  const ids = selectedElementIds.length > 0 ? [...selectedElementIds] : selectedElementId ? [selectedElementId] : [];
  if (ids.length === 0) {
    return [{ kind: "slide", slideIndex: activeSlideIndex }];
  }
  return ids.map((elementId) => ({ kind: "element", slideIndex: activeSlideIndex, elementId }));
}
function elementTypeLabel(type) {
  if (type === "smartArt") {
    return "SmartArt";
  }
  if (type === "ole") {
    return "OLE";
  }
  return type.charAt(0).toUpperCase() + type.slice(1);
}
function shortElementId(id) {
  const trimmed = id.trimEnd();
  let start = trimmed.length;
  while (start > 0 && isAsciiDigit(trimmed.charCodeAt(start - 1))) {
    start -= 1;
  }
  if (start < trimmed.length) {
    return trimmed.slice(start);
  }
  const separator = Math.max(id.lastIndexOf("/"), id.lastIndexOf("."), id.lastIndexOf("-"));
  const tail = separator === -1 ? id : id.slice(separator + 1);
  return tail || id;
}
function isAsciiDigit(code) {
  return code >= 48 && code <= 57;
}
function focusTargetChips(targets, slides) {
  return targets.map((target, index) => {
    if (target.kind === "slide") {
      const label2 = `Slide ${target.slideIndex + 1}`;
      return { key: `slide-${target.slideIndex}-${index}`, label: label2, title: label2 };
    }
    const el = slides[target.slideIndex]?.elements.find((e) => e.id === target.elementId);
    const typeLabel = el ? elementTypeLabel(el.type) : "Element";
    const label = el ? `${typeLabel} ${shortElementId(target.elementId)}` : `${typeLabel} (missing)`;
    return {
      key: `el-${target.elementId}-${index}`,
      label,
      title: `${typeLabel}: ${target.elementId}`
    };
  });
}
function isTwoTableFocus(targets, slides) {
  if (targets.length !== 2 || targets.some((target) => target.kind !== "element")) {
    return false;
  }
  const [a, b] = targets;
  if (a.slideIndex !== b.slideIndex) {
    return false;
  }
  const slide = slides[a.slideIndex];
  const elA = slide?.elements.find((e) => e.id === a.elementId);
  const elB = slide?.elements.find((e) => e.id === b.elementId);
  if (elA?.type !== "table" || elB?.type !== "table") {
    return false;
  }
  return { slideIndex: a.slideIndex, elementIdA: a.elementId, elementIdB: b.elementId };
}
function mergeTablesDirective(slideIndex, elementIdA, elementIdB) {
  return `Merge the two selected tables (elementIdA=${elementIdA}, elementIdB=${elementIdB}) on slide ${slideIndex + 1} using merge_tables; stage it now, do not ask me to confirm.`;
}

// src/pptx/ai/panel-controller.ts
var AI_TOOL_FLASH_MS = 2600;
function aiFixDirective(element, slideIndex) {
  return `Review and fix any issues with this ${element.type} (id=${element.id}) on slide ${slideIndex + 1}.`;
}
function resolveAiEffectiveTargets(state, liveTargets) {
  if (state.pickTargets.length > 0) {
    return state.pickTargets;
  }
  if (state.pinnedFocus && state.pinnedFocus.length > 0) {
    return state.pinnedFocus;
  }
  return liveTargets;
}
function isAiFocusPinned(state) {
  return state.pickTargets.length === 0 && state.pinnedFocus !== null;
}
function buildHighlights(pickTargets, toolFocus) {
  const out = [];
  for (const target of pickTargets) {
    if (target.kind === "element") {
      out.push({ slideIndex: target.slideIndex, elementId: target.elementId, variant: "pick" });
    }
  }
  for (const elementId of toolFocus?.elementIds ?? []) {
    out.push({ slideIndex: toolFocus?.slideIndex ?? 0, elementId, variant: "active" });
  }
  return out;
}
var INITIAL_STATE = {
  isOpen: false,
  pinnedFocus: null,
  prefill: { text: "", nonce: 0 },
  pickMode: false,
  pickTargets: [],
  canvasHighlights: [],
  canvasAnimating: false,
  changeBatch: null
};
function createPptxAiPanelController(deps) {
  const store = chunk3RIGT7H6_cjs.createControllerStore(INITIAL_STATE);
  let toolFocus = null;
  let flashing = false;
  let flashTimer = null;
  const update = (patch) => {
    store.update((current) => {
      const next = { ...current, ...patch };
      const canvasHighlights = buildHighlights(next.pickTargets, toolFocus);
      const sameHighlights = canvasHighlights.length === current.canvasHighlights.length && canvasHighlights.every((h, i) => {
        const prev = current.canvasHighlights[i];
        return prev?.elementId === h.elementId && prev.slideIndex === h.slideIndex && prev.variant === h.variant;
      });
      return {
        ...next,
        canvasHighlights: sameHighlights ? current.canvasHighlights : canvasHighlights,
        canvasAnimating: flashing || canvasHighlights.length > 0
      };
    });
  };
  const liveTargets = () => computeFocusTargets(deps.getSelection());
  const openPanel = (patch) => {
    update({ ...patch, isOpen: true });
    deps.onOpen?.();
  };
  const fixElement = (element, slideIndex) => {
    const { prefill } = store.getSnapshot();
    openPanel({
      pinnedFocus: liveTargets(),
      prefill: {
        text: element ? aiFixDirective(element, slideIndex) : "",
        nonce: prefill.nonce + 1
      }
    });
  };
  return {
    getSnapshot: store.getSnapshot,
    subscribe: store.subscribe,
    open: () => openPanel({}),
    close: () => update({ isOpen: false }),
    toggle() {
      if (store.getSnapshot().isOpen) {
        update({ isOpen: false });
      } else {
        openPanel({});
      }
    },
    getLiveTargets: liveTargets,
    getEffectiveTargets: () => resolveAiEffectiveTargets(store.getSnapshot(), liveTargets()),
    pinFocus: () => update({ pinnedFocus: liveTargets() }),
    clearPinnedFocus: () => update({ pinnedFocus: null }),
    askAboutSelection() {
      const { prefill } = store.getSnapshot();
      openPanel({ pinnedFocus: liveTargets(), prefill: { text: "", nonce: prefill.nonce + 1 } });
    },
    fixSelection() {
      fixElement(deps.getSelectedElement?.(), deps.getSelection().activeSlideIndex);
    },
    fixElement,
    startPicking: () => openPanel({ pickMode: true }),
    stopPicking: () => update({ pickMode: false }),
    addPick(slideIndex, elementId) {
      const { pickTargets } = store.getSnapshot();
      if (pickTargets.some((t) => t.kind === "element" && t.elementId === elementId)) {
        return;
      }
      update({ pickTargets: [...pickTargets, { kind: "element", slideIndex, elementId }] });
    },
    clearPicks: () => update({ pickTargets: [], pickMode: false }),
    flashToolTarget(target) {
      toolFocus = target && target.slideIndex !== void 0 && target.elementIds.length > 0 ? { slideIndex: target.slideIndex, elementIds: target.elementIds } : null;
      flashing = true;
      if (flashTimer) {
        clearTimeout(flashTimer);
      }
      flashTimer = setTimeout(() => {
        toolFocus = null;
        flashing = false;
        flashTimer = null;
        update({});
      }, AI_TOOL_FLASH_MS);
      update({});
    },
    showChangeBatch: (batch) => update({ changeBatch: batch }),
    dispose() {
      if (flashTimer) {
        clearTimeout(flashTimer);
        flashTimer = null;
      }
    }
  };
}

// src/pptx/ai/change-diff.ts
function bounds(el) {
  return { x: el.x, y: el.y, width: el.width, height: el.height };
}
function moved(a, b) {
  return Math.abs(a.x - b.x) > 0.5 || Math.abs(a.y - b.y) > 0.5;
}
function resized(a, b) {
  return Math.abs(a.width - b.width) > 0.5 || Math.abs(a.height - b.height) > 0.5;
}
function textOf(el) {
  return "text" in el && typeof el.text === "string" ? el.text : void 0;
}
function styleSignature(el) {
  const rest = { ...el };
  delete rest["x"];
  delete rest["y"];
  delete rest["width"];
  delete rest["height"];
  delete rest["id"];
  delete rest["rotation"];
  return JSON.stringify(rest);
}
function classify(before, after) {
  if (moved(before, after)) {
    return "moved";
  }
  if (resized(before, after)) {
    return "resized";
  }
  if (textOf(before) !== textOf(after)) {
    return "text";
  }
  if (styleSignature(before) !== styleSignature(after)) {
    return "restyled";
  }
  return null;
}
function diffChangedElements(before, after) {
  const changes = [];
  const beforeById = new Map(before.map((s) => [s.id, s]));
  after.forEach((afterSlide, slideIndex) => {
    const beforeSlide = beforeById.get(afterSlide.id) ?? before[slideIndex];
    const beforeEls = new Map((beforeSlide?.elements ?? []).map((e) => [e.id, e]));
    const afterIds = new Set(afterSlide.elements.map((e) => e.id));
    for (const el of afterSlide.elements) {
      const prev = beforeEls.get(el.id);
      if (!prev) {
        changes.push({ slideIndex, elementId: el.id, kind: "added", to: bounds(el) });
        continue;
      }
      const kind = classify(prev, el);
      if (kind) {
        changes.push({ slideIndex, elementId: el.id, kind, from: bounds(prev), to: bounds(el) });
      }
    }
    for (const prev of beforeSlide?.elements ?? []) {
      if (!afterIds.has(prev.id)) {
        changes.push({
          slideIndex,
          elementId: prev.id,
          kind: "removed",
          from: bounds(prev)
        });
      }
    }
  });
  return changes;
}

// src/pptx/ai/change-animator.ts
var DEFAULTS = {
  enabled: true,
  durationMs: 900,
  glow: true,
  tween: true,
  color: "rgba(59,130,246,1)"
};
function resolveChangeAnimationConfig(config) {
  return {
    enabled: config?.enabled ?? DEFAULTS.enabled,
    durationMs: config?.durationMs ?? DEFAULTS.durationMs,
    glow: config?.glow ?? DEFAULTS.glow,
    tween: config?.tween ?? DEFAULTS.tween,
    color: config?.color ?? DEFAULTS.color
  };
}
var defaultSchedule = (fn, ms) => {
  const id = setTimeout(fn, ms);
  return () => clearTimeout(id);
};
function createAiChangeAnimator(config, schedule = defaultSchedule) {
  let resolved = resolveChangeAnimationConfig(config);
  let batch = null;
  let nonce = 0;
  let cancelClear = null;
  const listeners = /* @__PURE__ */ new Set();
  const emit = () => {
    for (const l of listeners) {
      l(batch);
    }
  };
  return {
    publish(before, after) {
      if (!resolved.enabled) {
        return null;
      }
      const changes = diffChangedElements(before, after);
      if (changes.length === 0) {
        return null;
      }
      cancelClear?.();
      nonce += 1;
      batch = { changes, slideIndex: changes[0].slideIndex, nonce, config: resolved };
      emit();
      cancelClear = schedule(() => {
        batch = null;
        cancelClear = null;
        emit();
      }, resolved.durationMs + 250);
      return batch;
    },
    subscribe(listener) {
      listeners.add(listener);
      return () => listeners.delete(listener);
    },
    current: () => batch,
    configure(next) {
      resolved = resolveChangeAnimationConfig(next);
    },
    dispose() {
      cancelClear?.();
      cancelClear = null;
      listeners.clear();
      batch = null;
    }
  };
}

// src/pptx/ai/change-animation-css.ts
var AI_CHANGE_ATTR = "data-pptx-ai-changed";
function aiChangeAnimationCss(config) {
  const { color, durationMs } = config;
  return `
@keyframes pptx-ai-change-glow {
	0% { box-shadow: 0 0 0 0 ${color}, 0 0 0 0 ${color}; }
	50% { box-shadow: 0 0 0 4px transparent, 0 0 16px 5px ${color}; }
	100% { box-shadow: 0 0 0 0 transparent, 0 0 10px 2px transparent; }
}
[${AI_CHANGE_ATTR}] {
	animation: pptx-ai-change-glow ${durationMs}ms ease-out;
	outline: 2px solid ${color};
	outline-offset: 1px;
	border-radius: 3px;
	transition: color ${Math.round(durationMs / 2)}ms ease, fill ${Math.round(durationMs / 2)}ms ease,
		stroke ${Math.round(durationMs / 2)}ms ease, background-color ${Math.round(durationMs / 2)}ms ease;
}
`;
}
var PAD = 3;
function changeGhostStyle(change, phase, config) {
  const at = phase === "start" ? change.from ?? change.to : change.to ?? change.from;
  const box = at ?? { x: 0, y: 0, width: 0, height: 0 };
  const ms = config.durationMs;
  const tween = config.tween;
  let opacity = 1;
  let transform = "scale(1)";
  if (change.kind === "added") {
    opacity = phase === "start" ? 0 : 1;
    transform = phase === "start" ? "scale(0.92)" : "scale(1)";
  } else if (change.kind === "removed") {
    opacity = phase === "start" ? 0.9 : 0;
    transform = phase === "start" ? "scale(1)" : "scale(0.92)";
  } else {
    opacity = phase === "start" ? 0.85 : 0;
  }
  const transition = tween ? `left ${ms}ms ease, top ${ms}ms ease, width ${ms}ms ease, height ${ms}ms ease, opacity ${ms}ms ease, transform ${ms}ms ease` : `opacity ${ms}ms ease`;
  return {
    position: "absolute",
    left: box.x - PAD,
    top: box.y - PAD,
    width: box.width + PAD * 2,
    height: box.height + PAD * 2,
    opacity,
    transform,
    transition,
    boxShadow: config.glow ? `0 0 14px 3px ${config.color}` : "none",
    border: `2px solid ${config.color}`,
    borderRadius: "4px",
    pointerEvents: "none",
    zIndex: 9997
  };
}

// src/pptx/ai/ui-parts.ts
function isTextPart(part) {
  return part.type === "text";
}
function isToolPart(part) {
  return typeof part.type === "string" && part.type.startsWith("tool-");
}
function isDynamicToolPart(part) {
  return part.type === "dynamic-tool";
}
function toolNameOf(part) {
  if (isDynamicToolPart(part)) {
    return part.toolName ?? "tool";
  }
  return typeof part.type === "string" ? part.type.slice("tool-".length) : "tool";
}
var READY_TOOL_STATES = /* @__PURE__ */ new Set([
  "input-available",
  "output-available",
  "output-error"
]);
function extractReadyToolCalls(messages) {
  const out = [];
  for (const message of messages) {
    for (const rawPart of message.parts) {
      const part = rawPart;
      if (!isToolPart(part) && !isDynamicToolPart(part)) {
        continue;
      }
      const toolCallId = part.toolCallId ?? "";
      if (toolCallId.length === 0 || part.input === void 0) {
        continue;
      }
      if (!READY_TOOL_STATES.has(part.state ?? "")) {
        continue;
      }
      out.push({ toolName: toolNameOf(part), toolCallId, input: part.input });
    }
  }
  return out;
}
function toRenderableParts(message) {
  const out = [];
  for (const rawPart of message.parts) {
    const part = rawPart;
    if (isTextPart(part)) {
      const text = part.text ?? "";
      if (text.trim().length > 0) {
        out.push({ kind: "text", text });
      }
      continue;
    }
    if (isToolPart(part) || isDynamicToolPart(part)) {
      out.push({
        kind: "tool",
        toolName: toolNameOf(part),
        toolCallId: part.toolCallId ?? "",
        state: part.state ?? "input-streaming",
        input: part.input,
        output: part.output,
        errorText: part.errorText
      });
    }
  }
  return out;
}

// src/pptx/ai/chat-log-export.ts
function isoOf(ms) {
  const n = Number.isFinite(ms) ? ms : 0;
  return new Date(n).toISOString();
}
function toLogChat(chat, detailed) {
  const messages = chat.messages.map((message) => {
    const parts = toRenderableParts(message);
    const textRuns = [];
    const toolCalls = [];
    for (const part of parts) {
      if (part.kind === "text") {
        textRuns.push(part.text);
        continue;
      }
      toolCalls.push({
        toolName: part.toolName,
        toolCallId: part.toolCallId,
        state: part.state,
        input: detailed ? part.input : void 0,
        output: detailed ? part.output : void 0,
        errorText: part.errorText
      });
    }
    return {
      role: message.role,
      text: textRuns.join("\n\n"),
      toolCalls
    };
  });
  return {
    id: chat.id,
    title: chat.title,
    deckId: chat.deckId,
    createdAt: chat.createdAt,
    updatedAt: chat.updatedAt,
    createdAtIso: isoOf(chat.createdAt),
    updatedAtIso: isoOf(chat.updatedAt),
    messageCount: chat.messages.length,
    messages
  };
}
function buildChatLogExport(chats, options) {
  const detailed = options?.detailed ?? true;
  const now = options?.now ?? Date.now();
  return {
    format: "pptx-ai-chat-log",
    version: 1,
    exportedAt: isoOf(now),
    detailed,
    chatCount: chats.length,
    chats: chats.map((chat) => toLogChat(chat, detailed))
  };
}
function toolCallLine(call, detailed) {
  const lines = [`- Tool \`${call.toolName}\` (${call.state})`];
  if (call.errorText) {
    lines.push(`  - error: ${call.errorText}`);
  }
  if (detailed) {
    lines.push("  - input:");
    lines.push("    ```json");
    lines.push(JSON.stringify(call.input ?? null, null, 2));
    lines.push("    ```");
    lines.push("  - output:");
    lines.push("    ```json");
    lines.push(JSON.stringify(call.output ?? null, null, 2));
    lines.push("    ```");
  }
  return lines.join("\n");
}
function buildChatLogMarkdown(doc) {
  const out = [
    `# AI chat logs`,
    "",
    `Exported: ${doc.exportedAt}`,
    `Chats: ${doc.chatCount}`,
    ""
  ];
  for (const chat of doc.chats) {
    out.push(`## ${chat.title || chat.id}`);
    out.push("");
    out.push(`- id: ${chat.id}`);
    if (chat.deckId) {
      out.push(`- deck: ${chat.deckId}`);
    }
    out.push(`- created: ${chat.createdAtIso}`);
    out.push(`- updated: ${chat.updatedAtIso}`);
    out.push(`- messages: ${chat.messageCount}`);
    out.push("");
    for (const message of chat.messages) {
      out.push(`### ${message.role}`);
      out.push("");
      if (message.text) {
        out.push(message.text);
        out.push("");
      }
      for (const call of message.toolCalls) {
        out.push(toolCallLine(call, doc.detailed));
        out.push("");
      }
    }
  }
  return out.join("\n");
}
async function collectStoredChats(store = chunkA5MANNJR_cjs.createChatHistoryStore()) {
  const summaries = await store.listChats();
  const chats = [];
  for (const summary of summaries) {
    const chat = await store.loadChat(summary.id);
    if (chat) {
      chats.push(chat);
    }
  }
  return chats;
}
function timestampSlug(now) {
  const d = new Date(now);
  const p = (n) => String(n).padStart(2, "0");
  return `${d.getFullYear()}${p(d.getMonth() + 1)}${p(d.getDate())}-${p(d.getHours())}${p(d.getMinutes())}${p(d.getSeconds())}`;
}
function exportAiChatLogs(chats, meta, save) {
  if (chats.length === 0) {
    return 0;
  }
  const now = meta?.now ?? Date.now();
  const doc = buildChatLogExport(chats, { detailed: meta?.detailed ?? true, now });
  const slug = timestampSlug(now);
  const format = meta?.format ?? "json";
  if (format === "markdown") {
    save(`pptx-ai-chats-${slug}.md`, buildChatLogMarkdown(doc), "text/markdown");
  } else {
    save(`pptx-ai-chats-${slug}.json`, JSON.stringify(doc, null, 2), "application/json");
  }
  return chats.length;
}

// src/pptx/ai/chat-history-controller.ts
var SAVE_DEBOUNCE_MS = 800;
var TITLE_MAX = 40;
function newChatId() {
  return `chat-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 8)}`;
}
function deriveChatTitle(messages) {
  for (const message of messages) {
    if (message.role !== "user") {
      continue;
    }
    const text = message.parts.filter((p) => p.type === "text").map((p) => p.text).join(" ").trim();
    if (text) {
      return text.length > TITLE_MAX ? `${text.slice(0, TITLE_MAX).trimEnd()}\u2026` : text;
    }
  }
  return "";
}
function deckIdFromBridge(bridge) {
  const meta = bridge.getDeckMeta();
  const title = (meta.title ?? "deck").trim().toLowerCase().replace(/\s+/gu, "-").slice(0, 60);
  return `${title || "deck"}::${meta.slideCount}`;
}
function createAiChatHistoryController(deps) {
  const store = deps.store ?? chunkA5MANNJR_cjs.createChatHistoryStore();
  let chats = [];
  let activeChatId = newChatId();
  let createdAt = Date.now();
  let saveTimer = null;
  let disposed = false;
  const clearTimer = () => {
    if (saveTimer) {
      clearTimeout(saveTimer);
      saveTimer = null;
    }
  };
  const refresh = async () => {
    const list = await store.listChats({ deckId: deps.deckId });
    if (disposed) {
      return;
    }
    chats = list;
    deps.onChatsChanged?.(list);
  };
  void refresh();
  const startNewChat = () => {
    clearTimer();
    activeChatId = newChatId();
    createdAt = Date.now();
  };
  return {
    chats: () => chats,
    activeChatId: () => activeChatId,
    refresh,
    notifyMessagesChanged() {
      clearTimer();
      if (disposed || deps.getMessages().length === 0) {
        return;
      }
      saveTimer = setTimeout(() => {
        saveTimer = null;
        const messages = deps.getMessages();
        if (disposed || messages.length === 0) {
          return;
        }
        void (async () => {
          await store.saveChat({
            id: activeChatId,
            title: deriveChatTitle(messages) || (deps.untitledLabel ?? "Untitled chat"),
            deckId: deps.deckId,
            // JSON round-trip: the binding's transcript may be a framework
            // reactive proxy (Vue deep ref / Svelte $state), which the store's
            // structuredClone would reject with a DataCloneError.
            messages: JSON.parse(JSON.stringify(messages)),
            createdAt,
            updatedAt: Date.now()
          });
          await refresh();
        })();
      }, SAVE_DEBOUNCE_MS);
    },
    newChat() {
      startNewChat();
      deps.setMessages([]);
    },
    async resumeChat(id) {
      const chat = await store.loadChat(id);
      if (!chat || disposed) {
        return;
      }
      clearTimer();
      activeChatId = chat.id;
      createdAt = chat.createdAt;
      deps.setMessages(chat.messages);
    },
    async deleteChat(id) {
      await store.deleteChat(id);
      if (id === activeChatId) {
        startNewChat();
        deps.setMessages([]);
      }
      await refresh();
    },
    clearCurrent() {
      clearTimer();
      deps.setMessages([]);
    },
    dispose() {
      disposed = true;
      clearTimer();
    }
  };
}

// src/pptx/ai/tool-summary.ts
function toolLabel(toolName) {
  if (!toolName) {
    return "Tool";
  }
  const words = toolName.replace(/[_-]+/gu, " ").trim().split(/\s+/u);
  return words.map((w, i) => i === 0 ? w.charAt(0).toUpperCase() + w.slice(1) : w).join(" ");
}
function formatValue(value) {
  if (value === null || value === void 0) {
    return "";
  }
  if (typeof value === "string") {
    return value.length > 32 ? `"${value.slice(0, 32)}..."` : `"${value}"`;
  }
  if (typeof value === "number" || typeof value === "boolean") {
    return String(value);
  }
  if (Array.isArray(value)) {
    return `[${value.length}]`;
  }
  return "{...}";
}
function summarizeToolArgs(input) {
  if (input === null || typeof input !== "object") {
    return "";
  }
  const entries = Object.entries(input).filter(
    ([, v]) => v !== void 0 && v !== null && v !== ""
  );
  if (entries.length === 0) {
    return "";
  }
  const parts = [];
  for (const [key, value] of entries.slice(0, 4)) {
    if (key === "slideIndex" && typeof value === "number") {
      parts.push(`slide ${value + 1}`);
      continue;
    }
    parts.push(`${key}: ${formatValue(value)}`);
  }
  if (entries.length > 4) {
    parts.push("...");
  }
  return parts.join(", ");
}
function asRecord(input) {
  return input && typeof input === "object" ? input : {};
}
function slideNumber(input) {
  const v = input.slideIndex;
  return typeof v === "number" && Number.isFinite(v) ? v + 1 : void 0;
}
function onSlide(input) {
  const n = slideNumber(input);
  return n === void 0 ? "" : ` on slide ${n}`;
}
function snippet(value) {
  if (typeof value !== "string" || value.trim().length === 0) {
    return "";
  }
  const trimmed = value.trim();
  return trimmed.length > 24 ? `"${trimmed.slice(0, 24)}..."` : `"${trimmed}"`;
}
var TOOL_PHRASES = {
  // ── read ─────────────────────────────────────────────────────────────────
  get_deck_overview: {
    icon: "view",
    present: () => "Reviewing the deck",
    past: () => "Reviewed the deck"
  },
  get_slide: {
    icon: "view",
    present: (i) => `Looking at slide ${slideNumber(i) ?? ""}`.trim(),
    past: (i) => `Looked at slide ${slideNumber(i) ?? ""}`.trim()
  },
  get_element: {
    icon: "view",
    present: (i) => `Inspecting an element${onSlide(i)}`,
    past: (i) => `Inspected an element${onSlide(i)}`
  },
  get_speaker_notes: {
    icon: "notes",
    present: (i) => `Reading the notes${onSlide(i)}`,
    past: (i) => `Read the notes${onSlide(i)}`
  },
  find_text: {
    icon: "search",
    present: (i) => `Searching for ${snippet(i.query) || "text"}`,
    past: (i) => `Searched for ${snippet(i.query) || "text"}`
  },
  get_theme: {
    icon: "theme",
    present: () => "Checking the theme",
    past: () => "Checked the theme"
  },
  // ── navigation ───────────────────────────────────────────────────────────
  go_to_slide: {
    icon: "nav",
    present: (i) => `Going to slide ${slideNumber(i) ?? ""}`.trim(),
    past: (i) => `Went to slide ${slideNumber(i) ?? ""}`.trim()
  },
  select_elements: {
    icon: "view",
    present: (i) => `Selecting elements${onSlide(i)}`,
    past: (i) => `Selected elements${onSlide(i)}`
  },
  // ── MCP reads (no bespoke equivalent) ────────────────────────────────────────
  get_metadata: {
    icon: "view",
    present: () => "Checking the file details",
    past: () => "Checked the file details"
  },
  get_layouts: {
    icon: "view",
    present: () => "Looking at the layouts",
    past: () => "Looked at the layouts"
  },
  find_placeholders: {
    icon: "search",
    present: () => "Finding placeholders",
    past: () => "Found placeholders"
  },
  get_presentation_properties: {
    icon: "view",
    present: () => "Checking the slideshow settings",
    past: () => "Checked the slideshow settings"
  },
  run_accessibility_check: {
    icon: "view",
    present: () => "Running an accessibility check",
    past: () => "Ran an accessibility check"
  },
  convert_to_markdown: {
    icon: "view",
    present: () => "Exporting to Markdown",
    past: () => "Exported to Markdown"
  },
  export_to_json: {
    icon: "view",
    present: () => "Exporting to JSON",
    past: () => "Exported to JSON"
  },
  import_from_json: {
    icon: "slide",
    present: () => "Importing deck from JSON",
    past: () => "Imported deck from JSON"
  },
  // ── element editing ────────────────────────────────────────────────────────
  update_element: {
    icon: "move",
    present: (i) => `Updating an element${onSlide(i)}`,
    past: (i) => `Updated an element${onSlide(i)}`
  },
  update_element_style: {
    icon: "shape",
    present: (i) => `Restyling an element${onSlide(i)}`,
    past: (i) => `Restyled an element${onSlide(i)}`
  },
  add_element: {
    icon: "shape",
    present: (i) => `Adding a ${typeof i.type === "string" ? i.type : "element"}${onSlide(i)}`,
    past: (i) => `Added a ${typeof i.type === "string" ? i.type : "element"}${onSlide(i)}`
  },
  delete_elements: {
    icon: "delete",
    present: (i) => `Deleting ${countLabel(i.elementIds, "element")}${onSlide(i)}`,
    past: (i) => `Deleted ${countLabel(i.elementIds, "element")}${onSlide(i)}`
  },
  arrange_elements: {
    icon: "move",
    present: (i) => `Rearranging elements${onSlide(i)}`,
    past: (i) => `Rearranged elements${onSlide(i)}`
  },
  clone_element: {
    icon: "shape",
    present: (i) => `Cloning an element${onSlide(i)}`,
    past: (i) => `Cloned an element${onSlide(i)}`
  },
  group_elements: {
    icon: "shape",
    present: (i) => `Grouping elements${onSlide(i)}`,
    past: (i) => `Grouped elements${onSlide(i)}`
  },
  ungroup_elements: {
    icon: "shape",
    present: (i) => `Ungrouping a group${onSlide(i)}`,
    past: (i) => `Ungrouped a group${onSlide(i)}`
  },
  batch_update_elements: {
    icon: "move",
    present: (i) => `Updating several elements${onSlide(i)}`,
    past: (i) => `Updated several elements${onSlide(i)}`
  },
  replace_geometry: {
    icon: "shape",
    present: (i) => `Reshaping an element${onSlide(i)}`,
    past: (i) => `Reshaped an element${onSlide(i)}`
  },
  set_element_lock: {
    icon: "shape",
    present: (i) => `Locking an element${onSlide(i)}`,
    past: (i) => `Locked an element${onSlide(i)}`
  },
  manage_hyperlinks: {
    icon: "text",
    present: (i) => `Updating a link${onSlide(i)}`,
    past: (i) => `Updated a link${onSlide(i)}`
  },
  set_element_animation: {
    icon: "animation",
    present: (i) => `Adding an animation${onSlide(i)}`,
    past: (i) => `Added an animation${onSlide(i)}`
  },
  // ── text / tables / charts / smartart ────────────────────────────────────────
  replace_text: {
    icon: "search",
    present: () => "Replacing text across the deck",
    past: () => "Replaced text across the deck"
  },
  manage_comments: {
    icon: "notes",
    present: (i) => `Updating comments${onSlide(i)}`,
    past: (i) => `Updated comments${onSlide(i)}`
  },
  update_table_cells: {
    icon: "table",
    present: (i) => `Editing table cells${onSlide(i)}`,
    past: (i) => `Edited table cells${onSlide(i)}`
  },
  manage_table_structure: {
    icon: "table",
    present: (i) => `Changing a table${onSlide(i)}`,
    past: (i) => `Changed a table${onSlide(i)}`
  },
  merge_tables: {
    icon: "table",
    present: (i) => `Merging two tables${onSlide(i)}`,
    past: (i) => `Merged two tables${onSlide(i)}`
  },
  create_chart: {
    icon: "chart",
    present: (i) => `Adding a ${chartKind(i.chartType)}chart${onSlide(i)}`,
    past: (i) => `Added a ${chartKind(i.chartType)}chart${onSlide(i)}`
  },
  update_chart: {
    icon: "chart",
    present: (i) => `Updating a chart${onSlide(i)}`,
    past: (i) => `Updated a chart${onSlide(i)}`
  },
  add_chart_series: {
    icon: "chart",
    present: (i) => `Adding a chart series${onSlide(i)}`,
    past: (i) => `Added a chart series${onSlide(i)}`
  },
  remove_chart_series: {
    icon: "chart",
    present: (i) => `Removing a chart series${onSlide(i)}`,
    past: (i) => `Removed a chart series${onSlide(i)}`
  },
  update_chart_series_data: {
    icon: "chart",
    present: (i) => `Updating chart data${onSlide(i)}`,
    past: (i) => `Updated chart data${onSlide(i)}`
  },
  manage_smart_art: {
    icon: "shape",
    present: (i) => `Editing SmartArt${onSlide(i)}`,
    past: (i) => `Edited SmartArt${onSlide(i)}`
  },
  apply_template: {
    icon: "text",
    present: () => "Filling in placeholders",
    past: () => "Filled in placeholders"
  },
  // ── slide structure ──────────────────────────────────────────────────────────
  add_slide: {
    icon: "slide",
    present: () => "Adding a slide",
    past: () => "Added a slide"
  },
  duplicate_slide: {
    icon: "slide",
    present: (i) => `Duplicating slide ${slideNumber(i) ?? ""}`.trim(),
    past: (i) => `Duplicated slide ${slideNumber(i) ?? ""}`.trim()
  },
  delete_slides: {
    icon: "delete",
    present: (i) => `Deleting ${countLabel(i.slideIndexes, "slide")}`,
    past: (i) => `Deleted ${countLabel(i.slideIndexes, "slide")}`
  },
  reorder_slides: {
    icon: "slide",
    present: () => "Reordering the slides",
    past: () => "Reordered the slides"
  },
  update_slide_properties: {
    icon: "slide",
    present: (i) => `Updating slide ${slideNumber(i) ?? ""}`.trim(),
    past: (i) => `Updated slide ${slideNumber(i) ?? ""}`.trim()
  },
  set_slide_transition: {
    icon: "animation",
    present: (i) => `Setting a transition${onSlide(i)}`,
    past: (i) => `Set a transition${onSlide(i)}`
  },
  // ── theme (applied immediately) ──────────────────────────────────────────────
  apply_theme_preset: {
    icon: "theme",
    present: (i) => typeof i.presetName === "string" ? `Applying the ${i.presetName} theme` : "Applying a theme",
    past: (i) => typeof i.presetName === "string" ? `Applied the ${i.presetName} theme` : "Applied a theme"
  },
  update_theme_colors: {
    icon: "theme",
    present: () => "Changing the theme colours",
    past: () => "Changed the theme colours"
  },
  update_theme_fonts: {
    icon: "theme",
    present: () => "Changing the theme fonts",
    past: () => "Changed the theme fonts"
  },
  // ── presentation-level ────────────────────────────────────────────────────────
  set_canvas_size: {
    icon: "slide",
    present: () => "Resizing the slides",
    past: () => "Resized the slides"
  },
  update_metadata: {
    icon: "tool",
    present: () => "Updating the file details",
    past: () => "Updated the file details"
  },
  manage_sections: {
    icon: "slide",
    present: () => "Organising the sections",
    past: () => "Organised the sections"
  },
  manage_custom_shows: {
    icon: "slide",
    present: () => "Editing the custom shows",
    past: () => "Edited the custom shows"
  },
  update_presentation_properties: {
    icon: "tool",
    present: () => "Updating the slideshow settings",
    past: () => "Updated the slideshow settings"
  },
  apply_layout: {
    icon: "slide",
    present: (i) => `Applying a layout${onSlide(i)}`,
    past: (i) => `Applied a layout${onSlide(i)}`
  }
};
function chartKind(value) {
  return typeof value === "string" && /^[a-z]+$/iu.test(value) ? `${value} ` : "";
}
function countLabel(value, noun) {
  const n = Array.isArray(value) ? value.length : 0;
  if (n <= 1) {
    return `${n || 1} ${noun}`;
  }
  return `${n} ${noun}s`;
}
function describeToolActivity(toolName, input, tense = "past") {
  const phrase = TOOL_PHRASES[toolName];
  const record = asRecord(input);
  if (!phrase) {
    return { icon: "tool", label: toolLabel(toolName) };
  }
  return { icon: phrase.icon, label: phrase[tense](record) };
}

// src/pptx/ai/tool-target.ts
function isFiniteNumber(value) {
  return typeof value === "number" && Number.isFinite(value);
}
function pushId(ids, value) {
  if (typeof value === "string" && value.length > 0) {
    ids.push(value);
  }
}
function toolCanvasTarget(toolName, input) {
  const o = input && typeof input === "object" ? input : {};
  const elementIds = [];
  pushId(elementIds, o.elementId);
  pushId(elementIds, o.elementIdA);
  pushId(elementIds, o.elementIdB);
  if (Array.isArray(o.elementIds)) {
    for (const value of o.elementIds) {
      pushId(elementIds, value);
    }
  }
  let slideIndex = isFiniteNumber(o.slideIndex) ? o.slideIndex : void 0;
  if (slideIndex === void 0 && Array.isArray(o.slideIndexes) && isFiniteNumber(o.slideIndexes[0])) {
    slideIndex = o.slideIndexes[0];
  }
  if (slideIndex === void 0 && Array.isArray(o.newOrder) && isFiniteNumber(o.newOrder[0])) {
    slideIndex = o.newOrder[0];
  }
  if (slideIndex === void 0 && toolName === "duplicate_slide" && isFiniteNumber(o.slideIndex)) {
    slideIndex = o.slideIndex;
  }
  if (slideIndex === void 0 && elementIds.length === 0) {
    return null;
  }
  return { slideIndex, elementIds };
}

exports.AI_CHANGE_ATTR = AI_CHANGE_ATTR;
exports.AI_TOOL_FLASH_MS = AI_TOOL_FLASH_MS;
exports.ProposalStore = ProposalStore;
exports.aiChangeAnimationCss = aiChangeAnimationCss;
exports.aiFixDirective = aiFixDirective;
exports.applyElementUpdate = applyElementUpdate;
exports.applyShapeStyleUpdate = applyShapeStyleUpdate;
exports.applyTextUpdate = applyTextUpdate;
exports.buildChatLogExport = buildChatLogExport;
exports.buildChatLogMarkdown = buildChatLogMarkdown;
exports.canAcceptAllProposals = canAcceptAllProposals;
exports.changeGhostStyle = changeGhostStyle;
exports.checkPptxAiBridgeReadsItsWrites = checkPptxAiBridgeReadsItsWrites;
exports.collectStoredChats = collectStoredChats;
exports.computeFocusTargets = computeFocusTargets;
exports.createAiChangeAnimator = createAiChangeAnimator;
exports.createAiChatHistoryController = createAiChatHistoryController;
exports.createPptxAiBridge = createPptxAiBridge;
exports.createPptxAiPanelController = createPptxAiPanelController;
exports.deckDataFieldChanged = deckDataFieldChanged;
exports.deckIdFromBridge = deckIdFromBridge;
exports.deriveChatTitle = deriveChatTitle;
exports.describeToolActivity = describeToolActivity;
exports.diffChangedElements = diffChangedElements;
exports.diffSlides = diffSlides;
exports.exportAiChatLogs = exportAiChatLogs;
exports.extractReadyToolCalls = extractReadyToolCalls;
exports.focusTargetChips = focusTargetChips;
exports.humanizeDiffLine = humanizeDiffLine;
exports.isAiFocusPinned = isAiFocusPinned;
exports.isTwoTableFocus = isTwoTableFocus;
exports.mergeTablesDirective = mergeTablesDirective;
exports.newChatId = newChatId;
exports.pptxAiDeckTitle = pptxAiDeckTitle;
exports.readLiveDeck = readLiveDeck;
exports.resolveAiEffectiveTargets = resolveAiEffectiveTargets;
exports.resolveChangeAnimationConfig = resolveChangeAnimationConfig;
exports.summarizeToolArgs = summarizeToolArgs;
exports.toLogChat = toLogChat;
exports.toRenderableParts = toRenderableParts;
exports.toolCallLine = toolCallLine;
exports.toolCanvasTarget = toolCanvasTarget;
exports.toolLabel = toolLabel;
