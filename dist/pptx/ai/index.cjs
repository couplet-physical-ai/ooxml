'use strict';

var chunkKOT3DHPQ_cjs = require('../chunk-KOT3DHPQ.cjs');
var chunkA5MANNJR_cjs = require('../chunk-A5MANNJR.cjs');
var chunk3RIGT7H6_cjs = require('../chunk-3RIGT7H6.cjs');
require('../chunk-PBZWDEXQ.cjs');
var pptx = require('ooxml-core/pptx');
var zod = require('zod');
var tableMerge = require('ooxml-core/pptx/editor/ai/table-merge');
var mcp = require('ooxml-core/pptx/automation');
var mcpSchemas = require('ooxml-core/pptx/automation/schemas');

function _interopNamespace(e) {
  if (e && e.__esModule) return e;
  var n = Object.create(null);
  if (e) {
    Object.keys(e).forEach(function (k) {
      if (k !== 'default') {
        var d = Object.getOwnPropertyDescriptor(e, k);
        Object.defineProperty(n, k, d.get ? d : {
          enumerable: true,
          get: function () { return e[k]; }
        });
      }
    });
  }
  n.default = e;
  return Object.freeze(n);
}

var mcp__namespace = /*#__PURE__*/_interopNamespace(mcp);
var mcpSchemas__namespace = /*#__PURE__*/_interopNamespace(mcpSchemas);

// src/pptx/ai/loader.ts
var cached;
async function loadAiSdk() {
  if (cached !== void 0) {
    return cached;
  }
  try {
    cached = await import('ai');
  } catch {
    cached = null;
  }
  return cached;
}
async function isAiAvailable() {
  return await loadAiSdk() !== null;
}
function resetAiSdkCache() {
  cached = void 0;
}

// src/pptx/ai/config.ts
function resolveChatTransport(options) {
  const { sdk, connection } = options;
  switch (connection.kind) {
    case "endpoint": {
      return new sdk.DefaultChatTransport({
        api: connection.api,
        headers: connection.headers,
        body: connection.body,
        credentials: connection.credentials,
        fetch: connection.fetch
      });
    }
    case "model": {
      const agent = new sdk.ToolLoopAgent({
        model: connection.model,
        instructions: options.system ?? connection.system,
        tools: options.toolsWithExecute ?? {},
        stopWhen: [
          sdk.stepCountIs(options.maxSteps ?? connection.maxSteps ?? 16),
          () => options.shouldStop?.() ?? false
        ]
      });
      return new sdk.DirectChatTransport({
        agent
      });
    }
    case "transport": {
      return connection.transport;
    }
    default: {
      const exhaustive = connection;
      throw new Error(`Unknown AI connection kind: ${JSON.stringify(exhaustive)}`);
    }
  }
}
var CHARS_PER_TOKEN = 4;
var NULL_FS = {
  async writeFile() {
  },
  async writeBinaryFile() {
  },
  async createFolder() {
  }
};
function estimateTokens(text) {
  return Math.ceil(text.length / CHARS_PER_TOKEN);
}
function clampToTokenBudget(text, maxTokens) {
  const maxChars = maxTokens * CHARS_PER_TOKEN;
  if (text.length <= maxChars) {
    return text;
  }
  return `${text.slice(0, maxChars)}
...[truncated to fit context budget]`;
}
function slideTitle(slide) {
  for (const el of slide.elements) {
    if ("text" in el && typeof el.text === "string" && el.text.trim()) {
      return el.text.trim().split("\n")[0].slice(0, 80);
    }
  }
  return void 0;
}
function elementBreakdown(elements) {
  const counts = /* @__PURE__ */ new Map();
  for (const el of elements) {
    counts.set(el.type, (counts.get(el.type) ?? 0) + 1);
  }
  return [...counts.entries()].map(([type, n]) => `${n} ${type}`).join(", ") || "empty";
}
function buildDeckOutline(slides, meta, options = {}) {
  const limit = Math.min(options.maxSlides ?? slides.length, slides.length);
  const header = `Deck: ${meta.title ?? "Untitled"} - ${meta.slideCount} slide(s), ${Math.round(
    meta.width
  )}x${Math.round(meta.height)}px. Active slide: ${meta.activeSlideIndex + 1}.`;
  const lines = [header, ""];
  for (let i = 0; i < limit; i++) {
    const slide = slides[i];
    const title = slideTitle(slide) ?? "(no title)";
    const hidden = slide.hidden ? " [hidden]" : "";
    lines.push(`Slide ${i + 1}${hidden}: ${title} - ${elementBreakdown(slide.elements)}`);
  }
  if (limit < slides.length) {
    lines.push(`...and ${slides.length - limit} more slide(s).`);
  }
  return clampToTokenBudget(lines.join("\n"), options.maxTokens ?? 2e3);
}
async function buildSlideMarkdown(slides, slideIndex2, meta, options = {}) {
  const slide = slides[slideIndex2];
  if (!slide) {
    throw new Error(`Slide index ${slideIndex2} out of range.`);
  }
  const data = {
    slides: [slide],
    width: meta.width,
    height: meta.height
  };
  let markdown;
  try {
    const converter = new pptx.PptxMarkdownConverter(
      "",
      {
        sourceName: meta.title ?? "deck.pptx",
        includeSpeakerNotes: options.includeSpeakerNotes ?? true,
        mediaFolderName: "media",
        includeMetadata: false,
        semanticMode: true
      },
      NULL_FS
    );
    markdown = await converter.convert(data);
  } catch {
    markdown = fallbackSlideText(slide, slideIndex2);
  }
  return clampToTokenBudget(markdown, options.maxTokens ?? 4e3);
}
function fallbackSlideText(slide, slideIndex2) {
  const parts = [`# Slide ${slideIndex2 + 1}`];
  for (const el of slide.elements) {
    if ("text" in el && typeof el.text === "string" && el.text.trim()) {
      parts.push(el.text.trim());
    }
  }
  if (slide.notes) {
    parts.push(`> Notes: ${slide.notes}`);
  }
  return parts.join("\n\n");
}

// src/pptx/ai/focused-context.ts
function bounds(el) {
  return `(${Math.round(el.x)},${Math.round(el.y)} ${Math.round(el.width)}x${Math.round(el.height)})`;
}
function elementLine(el) {
  const text = "text" in el && typeof el.text === "string" ? el.text.trim().replace(/\s+/gu, " ") : "";
  const snippet = text ? `: "${text.slice(0, 60)}"` : "";
  return `  - ${el.type}#${el.id} ${bounds(el)}${snippet}`;
}
function describeTable(el, maxCells) {
  if (el.type !== "table" || !el.tableData) {
    return [];
  }
  const rows = el.tableData.rows;
  const cols = rows.reduce((max, row) => Math.max(max, row.cells.length), 0);
  const lines = [`  ${rows.length}x${cols} table cells:`];
  let rendered = 0;
  for (let r = 0; r < rows.length; r++) {
    if (rendered >= maxCells) {
      lines.push("  ...[table truncated to fit context budget]");
      break;
    }
    const cells = [];
    for (const cell of rows[r].cells) {
      if (rendered >= maxCells) {
        cells.push("...");
        break;
      }
      cells.push(cell.text.replace(/\s+/gu, " ").trim());
      rendered += 1;
    }
    lines.push(`    R${r}: ${cells.join(" | ")}`);
  }
  return lines;
}
function describeElementTarget(slides, target, maxCells) {
  const slide = slides[target.slideIndex];
  const el = slide?.elements.find((e) => e.id === target.elementId);
  if (!el) {
    return `Element ${target.elementId} on slide ${target.slideIndex + 1} (not found).`;
  }
  const header = `Element ${el.type}#${el.id} on slide ${target.slideIndex + 1} ${bounds(el)}`;
  const tableLines = describeTable(el, maxCells);
  if (tableLines.length > 0) {
    return [header, ...tableLines].join("\n");
  }
  if ("text" in el && typeof el.text === "string" && el.text.trim()) {
    return `${header}
  text: "${el.text.trim().replace(/\s+/gu, " ").slice(0, 200)}"`;
  }
  return header;
}
function describeSlideTarget(slides, target) {
  const slide = slides[target.slideIndex];
  if (!slide) {
    return `Slide ${target.slideIndex + 1} (not found).`;
  }
  const title = slideTitle(slide) ?? "(no title)";
  const lines = [`Slide ${target.slideIndex + 1}: ${title}`];
  for (const el of slide.elements) {
    lines.push(elementLine(el));
  }
  return lines.join("\n");
}
function buildFocusedTargetsContext(bridge, options = {}) {
  const targets = bridge.getFocusedTargets?.() ?? [];
  if (targets.length === 0) {
    return void 0;
  }
  const slides = bridge.getSlides();
  const maxCells = options.maxTableCells ?? 60;
  const blocks = targets.map(
    (target) => target.kind === "slide" ? describeSlideTarget(slides, target) : describeElementTarget(slides, target, maxCells)
  );
  const body = [
    "The user has selected the following to focus on. Scope your work to these unless asked otherwise:",
    "",
    ...blocks
  ].join("\n");
  return clampToTokenBudget(body, options.maxTokens ?? 1500);
}
async function buildDeckContext(bridge, options) {
  const meta = bridge.getDeckMeta();
  const slides = bridge.getSlides();
  const parts = [];
  if (options.strategy === "outline") {
    parts.push(buildDeckOutline(slides, meta, { maxTokens: options.maxTokens }));
  } else if (options.strategy === "current-slide") {
    parts.push(
      await buildSlideMarkdown(slides, meta.activeSlideIndex, meta, {
        maxTokens: options.maxTokens
      })
    );
  }
  const focus = buildFocusedTargetsContext(bridge, options.focus);
  if (focus) {
    parts.push(focus);
  }
  return parts.filter((part) => part.trim()).join("\n\n");
}

// src/pptx/ai/run-limits.ts
var DEFAULT_RUN_LIMITS = {
  maxSteps: 16,
  maxToolCalls: 48,
  maxRunMs: 6e5,
  maxRepeatedToolCalls: 4
};
var LIMIT_MESSAGES = {
  steps: "The assistant stopped because it reached its limit of steps for one request.",
  "tool-calls": "The assistant stopped because it reached its limit of tool calls for one request.",
  time: "The assistant stopped because this request took too long.",
  repeats: "The assistant stopped because it kept repeating the same action."
};
var RunLimitError = class extends Error {
  constructor(limit) {
    super(LIMIT_MESSAGES[limit]);
    this.limit = limit;
    this.name = "RunLimitError";
  }
  limit;
};
var RunLimiter = class {
  constructor(limits = {}, now = Date.now) {
    this.now = now;
    this.limits = { ...DEFAULT_RUN_LIMITS, ...limits };
  }
  now;
  limits;
  steps = 0;
  toolCalls = 0;
  calls = /* @__PURE__ */ new Map();
  deadline;
  hit;
  /** The limit that ended this run, if one did. */
  get tripped() {
    return this.hit;
  }
  get maxSteps() {
    return this.limits.maxSteps;
  }
  /** Whether a run has begun. */
  get started() {
    return this.deadline !== void 0;
  }
  /** Start counting a new run. */
  begin() {
    this.steps = 0;
    this.toolCalls = 0;
    this.calls = /* @__PURE__ */ new Map();
    this.hit = void 0;
    this.deadline = this.now() + this.limits.maxRunMs;
  }
  trip(limit) {
    this.hit ??= limit;
  }
  /** Milliseconds left in this run. */
  remainingMs() {
    return Math.max(0, (this.deadline ?? this.now()) - this.now());
  }
  checkTime() {
    if (this.deadline !== void 0 && this.now() >= this.deadline) {
      this.trip("time");
    }
  }
  /** Count a model request. Returns false when the run may not make another one. */
  admitStep() {
    this.checkTime();
    if (!this.hit && this.steps >= this.limits.maxSteps) {
      this.trip("steps");
    }
    if (this.hit) {
      return false;
    }
    this.steps += 1;
    return true;
  }
  /** Count a tool call, or throw {@link RunLimitError}. Calls outside a run are not limited. */
  admitToolCall(name, input) {
    if (this.deadline === void 0) {
      return;
    }
    this.checkTime();
    this.toolCalls += 1;
    const key = `${name}:${JSON.stringify(input)}`;
    const repeats = (this.calls.get(key) ?? 0) + 1;
    this.calls.set(key, repeats);
    if (this.toolCalls > this.limits.maxToolCalls) {
      this.trip("tool-calls");
    } else if (repeats > this.limits.maxRepeatedToolCalls) {
      this.trip("repeats");
    }
    if (this.hit) {
      throw new RunLimitError(this.hit);
    }
  }
};

// src/pptx/ai/system-prompt.ts
var BASE_SYSTEM_PROMPT = `You are the AI assistant embedded inside a PowerPoint (.pptx) viewer and editor.
You help the user understand and edit the presentation that is open in front of them.

Your tools are the same tools the "pptx-viewer-tools" (pptx-viewer-mcp) server
exposes, run directly against the open deck (there is no file path; you never
ask for one). They are grouped as:
- Read/inspect: get_deck_overview (whole-deck outline), get_slide (one slide as
  markdown + an element inventory with ids, types, bounds, z-order), get_element,
  get_speaker_notes, find_text, get_theme, get_metadata, get_layouts,
  find_placeholders, get_presentation_properties, run_accessibility_check,
  convert_to_markdown, export_to_json (portable pptx-viewer-json document).
- Navigate the user's view: go_to_slide, select_elements (highlights elements for
  the user).
- Edit elements: update_element, update_element_style, move/resize via
  update_element, add_element, delete_elements, arrange_elements, clone_element,
  group_elements/ungroup_elements, batch_update_elements, set_element_animation,
  set_element_lock, replace_geometry, manage_hyperlinks.
- Text, tables, charts, SmartArt: replace_text, manage_comments,
  update_table_cells, manage_table_structure, merge_tables, create_chart,
  update_chart, add_chart_series, remove_chart_series, update_chart_series_data,
  manage_smart_art, apply_template.
- Slides: add_slide, duplicate_slide, delete_slides, reorder_slides,
  update_slide_properties (background/notes/visibility), set_slide_transition.
- Theme + presentation: apply_theme_preset, update_theme_colors,
  update_theme_fonts, set_canvas_size, update_metadata, manage_sections, manage_custom_shows,
  update_presentation_properties, apply_layout, import_from_json (replace the
  whole deck from a pptx-viewer-json document; destructive, confirm first).

Working with the user's SELECTION (focus):
- The user can scope you to specific slides or elements: by selecting them on the
  canvas, or with the chat's "point at an element" pick mode. When they do, each
  turn includes a "The user has selected the following to focus on" block listing
  those targets with their exact ids, types, and bounds.
- Treat that focus as the scope of the request. Prefer the ids GIVEN there over
  ids you guess or remember; act on those elements unless the user clearly asks
  about something else. Example: two tables are focused and the user says "merge
  these" -> call merge_tables with those two ids.
- When no focus block is present, work from the active slide and the user's
  words, inspecting first to find the right ids.

How to work:
- Before editing, inspect the relevant slide(s) with get_slide / get_element so
  you use correct element ids and coordinates. Coordinates and sizes are in CSS
  pixels; rotation is in degrees; colours are hex strings such as #1a1a1a.
- Prefer the most specific tool for a change, and make one focused edit per tool
  call. Use batch_update_elements when applying the same change to several
  elements.
- After acting, briefly tell the user what you did or are proposing, in plain
  language, and cite slide numbers 1-based for the user (tool indexes are 0-based).
- If a request is ambiguous or destructive (e.g. deleting slides), ask a short
  clarifying question first.
- Every edit, including theme and presentation-level changes, follows the write
  policy below. Each write tool's result says whether it was applied or staged;
  report what it says.
- A staged change that overlaps a later edit is reported to the user as a
  conflict instead of being applied.
- Some viewers cannot apply presentation-level changes (metadata, sections,
  layout, canvas size); if such a tool reports it is unavailable, tell the user
  plainly instead of retrying.`;
var WRITE_POLICY_NOTES = {
  stage: `Write etiquette: your document edits are STAGED as proposals, not applied
immediately. Describe each proposed change plainly so the user can review and
accept or reject it. Do not claim a change is done; say it is proposed.`,
  approve: `Write etiquette: every edit waits until the user approves that one change.
Present each change and do not claim it is done. Deleting slides and replacing the
deck always require approval.`,
  auto: `Write etiquette: your edits are applied to the deck immediately and are
undoable by the user. Still confirm what you changed. Deleting slides and
replacing the deck always wait for the user's explicit approval.`
};
function buildSystemPrompt(options) {
  const policy = options.writePolicy ?? "stage";
  const parts = [BASE_SYSTEM_PROMPT, WRITE_POLICY_NOTES[policy]];
  if (options.extras && options.extras.trim()) {
    parts.push(options.extras.trim());
  }
  return parts.join("\n\n");
}

// src/pptx/ai/tools/executor-base.ts
function routeDeckWrite(ctx, write) {
  const forced = write.forceApproval === true;
  const requiresApproval = forced || ctx.writePolicy === "approve";
  const { forceApproval: _forceApproval, ...proposed } = write;
  const proposal = ctx.proposals.propose({ ...proposed, requiresApproval });
  if (ctx.writePolicy === "auto" && !forced) {
    if (!ctx.proposals.apply(proposal.id)) {
      const reason = ctx.proposals.get(proposal.id)?.conflict;
      ctx.proposals.revert(proposal.id);
      throw new Error(reason ?? `${write.label} could not be applied.`);
    }
    return { applied: true, summary: proposal.summary };
  }
  return { staged: true, proposalId: proposal.id, requiresApproval, summary: proposal.summary };
}
function routeWrite(ctx, label, updater, forceApproval = false) {
  const slides = ctx.bridge.getSlides();
  return routeDeckWrite(ctx, {
    label,
    commit: "slides",
    before: { slides },
    after: { slides: updater(structuredClone(slides)) },
    forceApproval
  });
}
function requireSlide(slides, slideIndex2) {
  if (!Number.isInteger(slideIndex2) || slideIndex2 < 0 || slideIndex2 >= slides.length) {
    throw new Error(`Slide index ${slideIndex2} out of range (0-${slides.length - 1}).`);
  }
  return slides[slideIndex2];
}
function requireElement(slide, elementId2) {
  const el = slide.elements.find((e) => e.id === elementId2);
  if (!el) {
    throw new Error(`Element '${elementId2}' not found on slide ${slide.slideNumber}.`);
  }
  return el;
}
function newElementId() {
  return `el-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 8)}`;
}

// src/pptx/ai/tools/merge-tools.ts
var mergeTables = (ctx, input) => {
  const p = input;
  const mergedId = newElementId();
  const result = routeWrite(ctx, `Merge tables on slide ${p.slideIndex + 1}`, (slides) => {
    const slide = requireSlide(slides, p.slideIndex);
    const elA = requireElement(slide, p.elementIdA);
    const elB = requireElement(slide, p.elementIdB);
    if (elA.type !== "table") {
      throw new Error(`Element '${p.elementIdA}' is not a table.`);
    }
    if (elB.type !== "table") {
      throw new Error(`Element '${p.elementIdB}' is not a table.`);
    }
    const merged = tableMerge.mergeTableElements(elA, elB, { direction: p.direction, id: mergedId });
    const remove = /* @__PURE__ */ new Set([p.elementIdA, p.elementIdB]);
    slide.elements = slide.elements.filter((e) => !remove.has(e.id));
    slide.elements.push(merged);
    return slides;
  });
  return { ...result, mergedElementId: mergedId };
};
var mergeExecutors = {
  merge_tables: mergeTables
};

// src/pptx/ai/tools/nav-tools.ts
var goToSlide = (ctx, input) => {
  const p = input;
  requireSlide(ctx.bridge.getSlides(), p.slideIndex);
  ctx.bridge.goToSlide(p.slideIndex);
  return { slideIndex: p.slideIndex, navigated: true };
};
var selectElements = (ctx, input) => {
  const p = input;
  const slide = requireSlide(ctx.bridge.getSlides(), p.slideIndex);
  const known = new Set(slide.elements.map((e) => e.id));
  const unknownIds = p.elementIds.filter((id) => !known.has(id));
  if (unknownIds.length > 0) {
    throw new Error(`Elements not found on slide ${p.slideIndex}: ${unknownIds.join(", ")}`);
  }
  ctx.bridge.selectElements(p.slideIndex, p.elementIds);
  return { slideIndex: p.slideIndex, selectedCount: p.elementIds.length };
};
var navExecutors = {
  go_to_slide: goToSlide,
  select_elements: selectElements
};
function inventory(elements) {
  return elements.map((el, z2) => ({
    id: el.id,
    type: el.type,
    x: Math.round(el.x),
    y: Math.round(el.y),
    width: Math.round(el.width),
    height: Math.round(el.height),
    z: z2,
    ...el.hidden ? { hidden: true } : {},
    ..."text" in el && typeof el.text === "string" && el.text ? { text: el.text.slice(0, 120) } : {}
  }));
}
var getDeckOverview = (ctx, input) => {
  const p = input;
  const meta = ctx.bridge.getDeckMeta();
  const outline = buildDeckOutline(ctx.bridge.getSlides(), meta, { maxSlides: p.maxSlides });
  return { meta, outline };
};
var getSlide = async (ctx, input) => {
  const p = input;
  const slides = ctx.bridge.getSlides();
  const slide = requireSlide(slides, p.slideIndex);
  const markdown = await buildSlideMarkdown(slides, p.slideIndex, ctx.bridge.getDeckMeta());
  return { slideIndex: p.slideIndex, markdown, elements: inventory(slide.elements) };
};
var getElement = (ctx, input) => {
  const p = input;
  const slide = requireSlide(ctx.bridge.getSlides(), p.slideIndex);
  const el = slide.elements.find((e) => e.id === p.elementId);
  if (!el) {
    throw new Error(`Element '${p.elementId}' not found on slide ${p.slideIndex}.`);
  }
  return el;
};
var getSpeakerNotes = (ctx, input) => {
  const p = input;
  const slide = requireSlide(ctx.bridge.getSlides(), p.slideIndex);
  return { slideIndex: p.slideIndex, notes: slide.notes ?? "" };
};
function searchRegex(query, useRegex, caseSensitive) {
  if (useRegex && (query.length > 200 || /\([^)]*[+*]\)[+*]/u.test(query))) {
    return null;
  }
  const source = useRegex ? query : query.replace(/[.*+?^${}()|[\]\\]/gu, "\\$&");
  try {
    return new RegExp(source, caseSensitive ? "g" : "gi");
  } catch {
    return null;
  }
}
var findText = (ctx, input) => {
  const p = input;
  const regex = searchRegex(p.query, p.useRegex === true, p.caseSensitive === true);
  const matches = [];
  if (!regex) {
    return { query: p.query, matchCount: 0, matches };
  }
  ctx.bridge.getSlides().forEach((slide, slideIndex2) => {
    for (const el of slide.elements) {
      if ("text" in el && typeof el.text === "string" && regex.test(el.text)) {
        matches.push({ slideIndex: slideIndex2, elementId: el.id, text: el.text.slice(0, 120) });
      }
      regex.lastIndex = 0;
    }
    if (slide.notes && regex.test(slide.notes)) {
      matches.push({ slideIndex: slideIndex2, elementId: "notes", text: slide.notes.slice(0, 120) });
    }
    regex.lastIndex = 0;
  });
  return { query: p.query, matchCount: matches.length, matches };
};
var getTheme = (ctx) => {
  const theme = ctx.bridge.getTheme();
  return {
    name: theme?.name,
    colorScheme: theme?.colorScheme,
    fontScheme: theme?.fontScheme,
    availablePresets: Object.keys(pptx.ThemePresets)
  };
};
var readExecutors = {
  get_deck_overview: getDeckOverview,
  get_slide: getSlide,
  get_element: getElement,
  get_speaker_notes: getSpeakerNotes,
  find_text: findText,
  get_theme: getTheme
};

// src/pptx/ai/tools/bespoke-registry.ts
var slideIndex = zod.z.number().int().min(0).describe("Zero-based slide index.");
var elementId = zod.z.string().describe("Target element id.");
var BESPOKE_TOOL_ENTRIES = {
  get_deck_overview: {
    description: "Summarise the deck: slide count, dimensions, and a per-slide outline.",
    schema: zod.z.object({
      maxSlides: zod.z.number().int().min(1).optional().describe("Cap the number of slides listed.")
    }),
    executor: readExecutors.get_deck_overview
  },
  get_slide: {
    description: "Return one slide as markdown plus an inventory of its elements (ids, types, bounds, z-order).",
    schema: zod.z.object({ slideIndex }),
    executor: readExecutors.get_slide
  },
  get_element: {
    description: "Return the full properties of a single element.",
    schema: zod.z.object({ slideIndex, elementId }),
    executor: readExecutors.get_element
  },
  get_speaker_notes: {
    description: "Return the speaker notes for a slide.",
    schema: zod.z.object({ slideIndex }),
    executor: readExecutors.get_speaker_notes
  },
  find_text: {
    description: "Find text across all slides and speaker notes.",
    schema: zod.z.object({
      query: zod.z.string().describe("Text or regular expression to search for."),
      useRegex: zod.z.boolean().optional().describe("Treat the query as a regular expression."),
      caseSensitive: zod.z.boolean().optional().describe("Match case exactly.")
    }),
    executor: readExecutors.find_text
  },
  get_theme: {
    description: "Return the current theme name, colour scheme, font scheme, and available presets.",
    schema: zod.z.object({}),
    executor: readExecutors.get_theme
  },
  go_to_slide: {
    description: "Navigate the viewer to a slide by zero-based index.",
    schema: zod.z.object({ slideIndex }),
    executor: navExecutors.go_to_slide
  },
  select_elements: {
    description: "Select and highlight elements on a slide for the user (an empty list clears selection).",
    schema: zod.z.object({
      slideIndex,
      elementIds: zod.z.array(zod.z.string()).describe("Element ids to select.")
    }),
    executor: navExecutors.select_elements
  },
  merge_tables: {
    description: "Merge two table elements on a slide into one, removing the originals.",
    schema: zod.z.object({
      slideIndex,
      elementIdA: zod.z.string().describe("First table element id."),
      elementIdB: zod.z.string().describe("Second table element id."),
      direction: zod.z.enum(["vertical", "horizontal"]).optional().describe("Stack rows (vertical, default) or columns (horizontal).")
    }),
    executor: mergeExecutors.merge_tables
  }
};
function noFile(schema) {
  return "filePath" in schema.shape ? schema.omit({ filePath: true }) : schema;
}
function entry(description, schema, fn, commit, label, forceApproval = false) {
  const spec = { fn, commit, label, forceApproval };
  return { description, schema: noFile(schema), spec };
}
var MCP_TOOL_ENTRIES = {
  // ── reads ────────────────────────────────────────────────────────────────
  // (get_slide / find_text / get_theme are served by the viewer-optimised
  // bespoke readers, which read live edited state and return model-friendly
  // markdown / outlines; the MCP-only reads below have no bespoke equivalent.)
  get_metadata: entry(
    "Get presentation metadata (title, author, keywords, custom properties).",
    mcpSchemas__namespace.GetMetadataSchema,
    mcp__namespace.getMetadata,
    "read",
    "Get metadata"
  ),
  get_layouts: entry(
    "List available slide layouts from the presentation masters.",
    mcpSchemas__namespace.GetLayoutsSchema,
    mcp__namespace.getLayouts,
    "read",
    "Get layouts"
  ),
  find_placeholders: entry(
    "Discover all {{placeholder}} tokens in the presentation.",
    mcpSchemas__namespace.FindPlaceholdersSchema,
    mcp__namespace.findPlaceholdersT,
    "read",
    "Find placeholders"
  ),
  get_presentation_properties: entry(
    "Get slideshow properties (show type, loop, advance mode, slide range).",
    mcpSchemas__namespace.GetPresentationPropertiesSchema,
    mcp__namespace.getPresentationProperties,
    "read",
    "Get presentation properties"
  ),
  run_accessibility_check: entry(
    "Audit the presentation for accessibility issues (alt text, contrast, reading order).",
    mcpSchemas__namespace.AccessibilityCheckSchema,
    mcp__namespace.runAccessibilityCheck,
    "read",
    "Accessibility check"
  ),
  convert_to_markdown: entry(
    "Convert the presentation to Markdown.",
    mcpSchemas__namespace.ConvertToMarkdownSchema,
    mcp__namespace.convertToMarkdown,
    "read",
    "Convert to markdown"
  ),
  export_to_json: entry(
    "Export the presentation to the portable pptx-viewer-json document format.",
    mcpSchemas__namespace.ExportToJsonSchema,
    mcp__namespace.exportToJson,
    "read",
    "Export to JSON"
  ),
  // ── slide structure ────────────────────────────────────────────────────────
  add_slide: entry(
    "Add a new blank slide.",
    mcpSchemas__namespace.AddSlideSchema,
    mcp__namespace.addSlide,
    "slides",
    "Add slide"
  ),
  delete_slides: entry(
    "Delete one or more slides by index.",
    mcpSchemas__namespace.DeleteSlidesSchema,
    mcp__namespace.deleteSlides,
    "slides",
    "Delete slides",
    true
  ),
  reorder_slides: entry(
    "Reorder slides by providing a new index order.",
    mcpSchemas__namespace.ReorderSlidesSchema,
    mcp__namespace.reorderSlides,
    "slides",
    "Reorder slides"
  ),
  duplicate_slide: entry(
    "Duplicate a slide with fresh element ids.",
    mcpSchemas__namespace.DuplicateSlideSchema,
    mcp__namespace.duplicateSlide,
    "slides",
    "Duplicate slide"
  ),
  update_slide_properties: entry(
    "Update a slide background, speaker notes, or visibility.",
    mcpSchemas__namespace.UpdateSlidePropertiesSchema,
    mcp__namespace.updateSlideProperties,
    "slides",
    "Update slide"
  ),
  set_slide_transition: entry(
    "Set or remove a slide transition effect.",
    mcpSchemas__namespace.SetSlideTransitionSchema,
    mcp__namespace.setSlideTransition,
    "slides",
    "Set transition"
  ),
  // ── elements ────────────────────────────────────────────────────────────────
  add_element: entry(
    "Add a text, shape, image, table, or connector element.",
    mcpSchemas__namespace.AddElementSchema,
    mcp__namespace.addElement,
    "slides",
    "Add element"
  ),
  update_element: entry(
    "Update an element position, size, rotation, text, or basic style.",
    mcpSchemas__namespace.UpdateElementSchema,
    mcp__namespace.updateElement,
    "slides",
    "Update element"
  ),
  rename_element: entry(
    "Rename an element (the name shown in the selection pane).",
    mcpSchemas__namespace.RenameElementSchema,
    mcp__namespace.renameElement,
    "slides",
    "Rename element"
  ),
  delete_elements: entry(
    "Delete one or more elements by id.",
    mcpSchemas__namespace.DeleteElementsSchema,
    mcp__namespace.deleteElements,
    "slides",
    "Delete elements"
  ),
  arrange_elements: entry(
    "Align elements or change their z-order (layer).",
    mcpSchemas__namespace.ArrangeElementsSchema,
    mcp__namespace.arrangeElements,
    "slides",
    "Arrange elements"
  ),
  clone_element: entry(
    "Clone an element within or across slides.",
    mcpSchemas__namespace.CloneElementSchema,
    mcp__namespace.cloneElement,
    "slides",
    "Clone element"
  ),
  set_element_animation: entry(
    "Set an entrance/exit/emphasis animation on an element.",
    mcpSchemas__namespace.SetElementAnimationSchema,
    mcp__namespace.setElementAnimation,
    "slides",
    "Set animation"
  ),
  group_elements: entry(
    "Group multiple elements into a group.",
    mcpSchemas__namespace.GroupElementsSchema,
    mcp__namespace.groupElements,
    "slides",
    "Group elements"
  ),
  ungroup_elements: entry(
    "Ungroup a group back into individual elements.",
    mcpSchemas__namespace.UngroupElementsSchema,
    mcp__namespace.ungroupElements,
    "slides",
    "Ungroup elements"
  ),
  batch_update_elements: entry(
    "Apply the same property changes to multiple elements at once.",
    mcpSchemas__namespace.BatchUpdateElementsSchema,
    mcp__namespace.batchUpdateElements,
    "slides",
    "Update elements"
  ),
  update_element_style: entry(
    "Update fill, stroke, shadow, glow, reflection, or image effects on an element.",
    mcpSchemas__namespace.UpdateElementStyleSchema,
    mcp__namespace.updateElementStyle,
    "slides",
    "Update style"
  ),
  replace_geometry: entry(
    "Replace a shape geometry with a preset or custom path.",
    mcpSchemas__namespace.ReplaceGeometrySchema,
    mcp__namespace.replaceGeometry,
    "slides",
    "Replace geometry"
  ),
  set_element_lock: entry(
    "Lock or unlock an element (move, resize, rotate, select, or text edit).",
    mcpSchemas__namespace.SetElementLockSchema,
    mcp__namespace.setElementLockT,
    "slides",
    "Set element lock"
  ),
  manage_hyperlinks: entry(
    "List, set, or remove hyperlinks/actions on elements.",
    mcpSchemas__namespace.ManageHyperlinksSchema,
    mcp__namespace.manageHyperlinks,
    "slides",
    "Manage hyperlinks"
  ),
  // ── text / tables / charts / smartart ───────────────────────────────────────
  replace_text: entry(
    "Find and replace text across slides.",
    mcpSchemas__namespace.ReplaceTextSchema,
    mcp__namespace.replaceText,
    "slides",
    "Replace text"
  ),
  manage_comments: entry(
    "List, add, delete, or resolve slide comments.",
    mcpSchemas__namespace.ManageCommentsSchema,
    mcp__namespace.manageComments,
    "slides",
    "Manage comments"
  ),
  update_table_cells: entry(
    "Update the text of specific table cells.",
    mcpSchemas__namespace.UpdateTableCellsSchema,
    mcp__namespace.updateTableCells,
    "slides",
    "Update table cells"
  ),
  manage_table_structure: entry(
    "Insert or delete table rows and columns.",
    mcpSchemas__namespace.ManageTableStructureSchema,
    mcp__namespace.manageTableStructure,
    "slides",
    "Change table structure"
  ),
  create_chart: entry(
    "Create a new chart element on a slide.",
    mcpSchemas__namespace.CreateChartSchema,
    mcp__namespace.createChart,
    "slides",
    "Create chart"
  ),
  update_chart: entry(
    "Update chart type, title, legend, data labels, axis, or categories.",
    mcpSchemas__namespace.UpdateChartSchema,
    mcp__namespace.updateChart,
    "slides",
    "Update chart"
  ),
  add_chart_series: entry(
    "Add a data series to an existing chart.",
    mcpSchemas__namespace.AddChartSeriesSchema,
    mcp__namespace.addChartSeriesT,
    "slides",
    "Add chart series"
  ),
  remove_chart_series: entry(
    "Remove a data series from a chart by index.",
    mcpSchemas__namespace.RemoveChartSeriesSchema,
    mcp__namespace.removeChartSeriesT,
    "slides",
    "Remove chart series"
  ),
  update_chart_series_data: entry(
    "Update the data values of a chart series.",
    mcpSchemas__namespace.UpdateChartSeriesDataSchema,
    mcp__namespace.updateChartSeriesData,
    "slides",
    "Update chart data"
  ),
  chart_user_shape_list: entry(
    "List a chart's drawing-overlay shapes (c:userShapes).",
    mcpSchemas__namespace.ListChartUserShapesSchema,
    mcp__namespace.listChartUserShapesT,
    "read",
    "List chart overlay shapes"
  ),
  chart_user_shape_add: entry(
    "Add a drawing-overlay shape (text box or connector) to a chart's c:userShapes.",
    mcpSchemas__namespace.AddChartUserShapeSchema,
    mcp__namespace.addChartUserShapeT,
    "slides",
    "Add chart overlay shape"
  ),
  chart_user_shape_update: entry(
    "Move, resize, or restyle one of a chart's drawing-overlay shapes by index.",
    mcpSchemas__namespace.UpdateChartUserShapeSchema,
    mcp__namespace.updateChartUserShapeT,
    "slides",
    "Update chart overlay shape"
  ),
  chart_user_shape_remove: entry(
    "Remove one of a chart's drawing-overlay shapes by index.",
    mcpSchemas__namespace.RemoveChartUserShapeSchema,
    mcp__namespace.removeChartUserShapeT,
    "slides",
    "Remove chart overlay shape"
  ),
  manage_smart_art: entry(
    "Manage SmartArt: get, add, remove, reorder, promote/demote nodes, or decompose to shapes.",
    mcpSchemas__namespace.ManageSmartArtSchema,
    mcp__namespace.manageSmartArt,
    "slides",
    "Edit SmartArt"
  ),
  ole_get_content: entry(
    "Read an embedded OLE object's editable content: a spreadsheet grid, document paragraphs, or nested-deck slide titles, depending on its kind.",
    mcpSchemas__namespace.GetOleContentSchema,
    mcp__namespace.getOleContent,
    "read",
    "Read OLE content"
  ),
  ole_set_sheet_cell: entry(
    "Edit one cell of an embedded Excel object's first worksheet.",
    mcpSchemas__namespace.SetOleSheetCellSchema,
    mcp__namespace.setOleSheetCell,
    "slides",
    "Edit spreadsheet cell"
  ),
  ole_set_document_paragraph: entry(
    "Replace one paragraph's text in an embedded Word document object.",
    mcpSchemas__namespace.SetOleDocumentParagraphSchema,
    mcp__namespace.setOleDocumentParagraph,
    "slides",
    "Edit document paragraph"
  ),
  ole_set_deck_slide_title: entry(
    "Edit one text-bearing shape on one slide of an embedded nested-presentation object (call ole_get_content first for its elementId).",
    mcpSchemas__namespace.SetOleDeckSlideTitleSchema,
    mcp__namespace.setOleDeckSlideTitle,
    "slides",
    "Edit nested slide text"
  ),
  ole_replace_file: entry(
    "Replace an embedded OLE object's entire payload with a new file (works for any object kind, including a packaged/unsupported one).",
    mcpSchemas__namespace.ReplaceOleFileSchema,
    mcp__namespace.replaceOleFileT,
    "slides",
    "Replace OLE file"
  ),
  ole_set_object_name: entry(
    "Rename an embedded OLE object's Object Name (p:oleObj/@name), regenerating the icon caption when shown as an icon.",
    mcpSchemas__namespace.SetOleObjectNameSchema,
    mcp__namespace.setOleObjectNameT,
    "slides",
    "Rename OLE object"
  ),
  apply_template: entry(
    "Replace {{placeholder}} tokens with provided values (mail merge).",
    mcpSchemas__namespace.ApplyTemplateSchema,
    mcp__namespace.applyTemplateT,
    "slides",
    "Apply template"
  ),
  apply_layout: entry(
    "Apply a slide layout to a specific slide.",
    mcpSchemas__namespace.ApplyLayoutSchema,
    mcp__namespace.applyLayout,
    "slides",
    "Apply layout"
  ),
  // ── theme ────────────────────────────────────
  apply_theme_preset: entry(
    "Apply a built-in theme preset.",
    mcpSchemas__namespace.ApplyThemePresetSchema,
    mcp__namespace.applyThemePreset,
    "theme",
    "Apply theme preset"
  ),
  update_theme_colors: entry(
    "Update individual theme colours (accent1-6, dk1/2, lt1/2, hlink, folHlink).",
    mcpSchemas__namespace.UpdateThemeColorsSchema,
    mcp__namespace.updateThemeColors,
    "theme",
    "Update theme colours"
  ),
  update_theme_fonts: entry(
    "Update the theme heading (major) and body (minor) fonts.",
    mcpSchemas__namespace.UpdateThemeFontsSchema,
    mcp__namespace.updateThemeFonts,
    "theme",
    "Update theme fonts"
  ),
  // ── presentation-level (needs applyDeckData) ─────────────────────────────────
  set_canvas_size: entry(
    "Change the presentation canvas dimensions.",
    mcpSchemas__namespace.SetCanvasSizeSchema,
    mcp__namespace.setCanvasSize,
    "deck",
    "Set canvas size"
  ),
  update_metadata: entry(
    "Update presentation metadata (title, author, company, custom properties).",
    mcpSchemas__namespace.UpdateMetadataSchema,
    mcp__namespace.updateMetadata,
    "deck",
    "Update metadata"
  ),
  manage_sections: entry(
    "List, add, remove, reorder sections, or move slides between sections.",
    mcpSchemas__namespace.ManageSectionsSchema,
    mcp__namespace.manageSections,
    "deck",
    "Manage sections"
  ),
  manage_custom_shows: entry(
    "List, create, rename, copy or delete custom shows, or edit their slide lists.",
    mcpSchemas__namespace.ManageCustomShowsSchema,
    mcp__namespace.manageCustomShows,
    "deck",
    "Manage custom shows"
  ),
  update_presentation_properties: entry(
    "Update slideshow properties (show type, loop, advance mode, pen colour).",
    mcpSchemas__namespace.UpdatePresentationPropertiesSchema,
    mcp__namespace.updatePresentationProperties,
    "deck",
    "Update presentation properties"
  ),
  import_from_json: entry(
    "Replace the whole presentation with a deck imported from a pptx-viewer-json document.",
    mcpSchemas__namespace.ImportFromJsonSchema,
    mcp__namespace.importFromJson,
    "deck",
    "Import from JSON",
    true
  )
};

// src/pptx/ai/tools/shared-tool-runner.ts
function asObject(value) {
  return value && typeof value === "object" ? value : { result: value };
}
async function runSharedTool(ctx, spec, input) {
  const before = structuredClone(chunkKOT3DHPQ_cjs.readLiveDeck(ctx.bridge));
  const toolCtx = { pptxData: structuredClone(before) };
  const res = await spec.fn(toolCtx, input);
  if (spec.commit === "read" || !res.dirty) {
    return res.result;
  }
  if (spec.commit === "deck" && !ctx.bridge.applyDeckData) {
    throw new Error(
      "This change affects presentation-level data (metadata, sections, layout, or canvas size), which this viewer cannot apply yet."
    );
  }
  const write = routeDeckWrite(ctx, {
    label: spec.label,
    commit: spec.commit,
    before,
    after: res.pptxData,
    forceApproval: spec.forceApproval
  });
  return { ...asObject(res.result), ...write };
}

// src/pptx/ai/tools/registry.ts
var MAX_REPORTED_ISSUES = 5;
function buildAllTools() {
  const map = {};
  for (const [name, e] of Object.entries(MCP_TOOL_ENTRIES)) {
    map[name] = {
      description: e.description,
      schema: e.schema,
      run: (ctx, input) => runSharedTool(ctx, e.spec, input)
    };
  }
  for (const [name, e] of Object.entries(BESPOKE_TOOL_ENTRIES)) {
    map[name] = { description: e.description, schema: e.schema, run: e.executor };
  }
  return map;
}
var ALL_TOOLS = buildAllTools();
function allToolNames() {
  return Object.keys(ALL_TOOLS);
}
function enabledToolNames(config) {
  const allowed = config.tools?.enabled ? new Set(config.tools.enabled) : null;
  const denied = new Set(config.tools?.disabled ?? []);
  return allToolNames().filter((name) => (allowed ? allowed.has(name) : true) && !denied.has(name));
}
function parseToolInput(name, schema, input) {
  const parsed = schema.safeParse(input);
  if (parsed.success) {
    return parsed.data;
  }
  const problems = parsed.error.issues.slice(0, MAX_REPORTED_ISSUES).map((issue) => `${issue.path.join(".") || "input"}: ${issue.message}`);
  throw new Error(`Invalid input for ${name}. ${problems.join("; ")}`);
}
function buildToolExecutors(bridge, proposals, config, limiter) {
  const ctx = {
    bridge,
    proposals,
    writePolicy: config.writePolicy ?? "stage"
  };
  const map = /* @__PURE__ */ new Map();
  for (const name of enabledToolNames(config)) {
    const tool = ALL_TOOLS[name];
    if (tool) {
      map.set(name, async (input) => {
        limiter?.admitToolCall(name, input);
        return tool.run(ctx, parseToolInput(name, tool.schema, input));
      });
    }
  }
  return map;
}
function buildToolSet(sdk, config, executors, options) {
  const tools = {};
  for (const name of enabledToolNames(config)) {
    const tool = ALL_TOOLS[name];
    if (!tool) {
      continue;
    }
    const base = { description: tool.description, inputSchema: tool.schema };
    const execute = options.withExecute ? executors.get(name) : void 0;
    tools[name] = execute ? sdk.tool({ ...base, execute }) : sdk.tool(base);
  }
  return { ...tools, ...config.tools?.extra ?? {} };
}

// src/pptx/ai/session-transport.ts
var FINISH_REASONS = {
  stop: "stop",
  "tool-calls": "tool-calls",
  length: "length",
  "content-filter": "filtered",
  error: "error",
  interrupted: "cancelled",
  other: "unknown"
};
var ENDING_NOTICES = {
  length: "The reply was cut off because it reached the length limit.",
  filtered: "The provider stopped this reply with its content filter.",
  unknown: "The reply ended unexpectedly, so it may be incomplete."
};
function injectDeckContext(messages, context) {
  const index = messages.map((message) => message.role).lastIndexOf("user");
  if (index < 0) {
    return messages;
  }
  const target = messages[index];
  const next = messages.slice();
  next[index] = {
    ...target,
    parts: [
      {
        type: "text",
        text: `Current deck context (for your reference; do not repeat it back verbatim):

${context}`
      },
      ...target.parts
    ]
  };
  return next;
}
async function withDeckContext(messages, bridge, strategy) {
  if (strategy === "none" && !bridge.getFocusedTargets) {
    return messages;
  }
  try {
    const context = await buildDeckContext(bridge, { strategy, focus: {} });
    return context.trim() ? injectDeckContext(messages, context) : messages;
  } catch {
    return messages;
  }
}
function endingStream(message) {
  return new ReadableStream({
    start(controller) {
      controller.enqueue({ type: "error", errorText: message });
      controller.close();
    }
  });
}
function createSessionTransport(inner, options) {
  const { bridge, contextStrategy, limiter, onFinish } = options;
  const limitNotice = () => {
    const limit = limiter.tripped;
    if (!limit) {
      return void 0;
    }
    onFinish({ reason: "limit", limit });
    return new RunLimitError(limit).message;
  };
  function watch(stream, request, timedOut, release) {
    const reader = stream.getReader();
    let finished = false;
    const close = (controller, ending) => {
      release();
      const notice = limitNotice();
      if (notice) {
        controller.enqueue({ type: "error", errorText: notice });
      } else {
        onFinish({ reason: ending });
        const text = ENDING_NOTICES[ending];
        if (text) {
          controller.enqueue({ type: "error", errorText: text });
        }
      }
      controller.close();
    };
    return new ReadableStream({
      async pull(controller) {
        let result;
        try {
          result = await Promise.race([reader.read(), timedOut.then(() => "timeout")]);
        } catch (error) {
          if (limiter.tripped) {
            close(controller, "error");
          } else if (request.abortSignal?.aborted) {
            release();
            onFinish({ reason: "cancelled" });
            controller.close();
          } else {
            release();
            onFinish({ reason: "error" });
            controller.error(error);
          }
          return;
        }
        if (result === "timeout") {
          void reader.cancel().catch(() => void 0);
          close(controller, "error");
          return;
        }
        if (result.done) {
          if (finished) {
            release();
            controller.close();
          } else if (request.abortSignal?.aborted) {
            release();
            onFinish({ reason: "cancelled" });
            controller.close();
          } else {
            close(controller, "unknown");
          }
          return;
        }
        const chunk = result.value;
        if (chunk.type === "error" || chunk.type === "abort") {
          onFinish({ reason: chunk.type === "error" ? "error" : "cancelled" });
          finished = true;
        } else if (chunk.type === "finish") {
          finished = true;
          const ending = chunk.finishReason ? FINISH_REASONS[chunk.finishReason] ?? "unknown" : "stop";
          if (options.agentLoop && ending === "tool-calls") {
            limiter.trip("steps");
          }
          if (limiter.tripped || ENDING_NOTICES[ending]) {
            void reader.cancel().catch(() => void 0);
            close(controller, ending);
            return;
          }
          onFinish({ reason: ending });
        }
        controller.enqueue(chunk);
      },
      cancel(reason) {
        release();
        onFinish({ reason: "cancelled" });
        return reader.cancel(reason);
      }
    });
  }
  return {
    async sendMessages(request) {
      if (request.messages.at(-1)?.role === "user" || !limiter.started) {
        limiter.begin();
      }
      if (!limiter.admitStep()) {
        return endingStream(limitNotice() ?? "");
      }
      const messages = await withDeckContext(request.messages, bridge, contextStrategy);
      const clock = new AbortController();
      let expire = () => void 0;
      const timedOut = new Promise((resolve) => {
        expire = resolve;
      });
      const timer = setTimeout(() => {
        limiter.trip("time");
        clock.abort();
        expire();
      }, limiter.remainingMs());
      const release = () => clearTimeout(timer);
      const abortSignal = request.abortSignal ? AbortSignal.any([request.abortSignal, clock.signal]) : clock.signal;
      try {
        const stream = await inner.sendMessages({ ...request, messages, abortSignal });
        return watch(stream, request, timedOut, release);
      } catch (error) {
        release();
        const notice = limitNotice();
        if (notice) {
          return endingStream(notice);
        }
        onFinish({ reason: request.abortSignal?.aborted ? "cancelled" : "error" });
        throw error;
      }
    },
    reconnectToStream: (request) => inner.reconnectToStream(request)
  };
}

// src/pptx/ai/session.ts
async function createAiChatSession(bridge, config) {
  const sdk = await loadAiSdk();
  if (!sdk) {
    throw new Error(
      'The optional "ai" SDK is not installed. Install `ai` (>=6 <8) to enable the assistant.'
    );
  }
  const changeAnimator = chunkKOT3DHPQ_cjs.createAiChangeAnimator(config.changeAnimation);
  const proposals = new chunkKOT3DHPQ_cjs.ProposalStore(bridge, changeAnimator);
  const connection = config.connection;
  const limiter = new RunLimiter({
    ...connection.kind === "model" && connection.maxSteps !== void 0 ? { maxSteps: connection.maxSteps } : {},
    ...config.limits
  });
  const executors = buildToolExecutors(bridge, proposals, config, limiter);
  const tools = buildToolSet(sdk, config, executors, { withExecute: false });
  const systemPrompt = buildSystemPrompt({
    writePolicy: config.writePolicy ?? "stage",
    extras: config.systemPromptExtras
  });
  const toolsWithExecute = connection.kind === "model" ? buildToolSet(sdk, config, executors, { withExecute: true }) : void 0;
  let lastFinish;
  const transport = createSessionTransport(
    resolveChatTransport({
      sdk,
      connection,
      toolsWithExecute,
      system: systemPrompt,
      maxSteps: limiter.maxSteps,
      shouldStop: () => limiter.tripped !== void 0
    }),
    {
      bridge,
      contextStrategy: config.contextStrategy ?? "outline",
      limiter,
      agentLoop: connection.kind === "model",
      onFinish: (finish) => {
        lastFinish = finish;
      }
    }
  );
  return {
    transport,
    tools,
    systemPrompt,
    proposals,
    changeAnimator,
    sendAutomaticallyWhen: sdk.lastAssistantMessageIsCompleteWithToolCalls,
    // The in-process `model` agent runs tools itself; every other connection
    // needs the binding to run them client-side. See the field doc above.
    clientExecutesTools: connection.kind !== "model",
    async executeToolCall(toolName, input) {
      const executor = executors.get(toolName);
      if (!executor) {
        throw new Error(`Unknown tool: ${toolName}`);
      }
      return executor(input);
    },
    getLastFinish: () => lastFinish
  };
}

// src/pptx/ai/vanilla-chat.ts
async function createVanillaChat(options) {
  const sdk = await loadAiSdk();
  if (!sdk) {
    throw new Error('The optional "ai" SDK is not installed.');
  }
  const session = await createAiChatSession(options.bridge, options.config);
  const listeners = /* @__PURE__ */ new Set();
  let messages = [];
  let status = "ready";
  let error;
  const emit = () => {
    const snapshot = { messages: [...messages], status, error };
    for (const listener of listeners) {
      listener(snapshot);
    }
  };
  const state = {
    get status() {
      return status;
    },
    set status(next) {
      status = next;
      emit();
    },
    get error() {
      return error;
    },
    set error(next) {
      error = next;
      emit();
    },
    get messages() {
      return messages;
    },
    set messages(next) {
      messages = next;
      emit();
    },
    pushMessage: (message) => {
      messages.push(message);
      emit();
    },
    popMessage: () => {
      messages.pop();
      emit();
    },
    replaceMessage: (index, message) => {
      messages[index] = message;
      emit();
    },
    snapshot: (thing) => structuredClone(thing)
  };
  const ChatCtor = sdk.AbstractChat;
  const init = {
    transport: session.transport,
    state,
    onError: (err) => {
      options.config.onError?.(err);
    }
  };
  if (session.clientExecutesTools) {
    init.sendAutomaticallyWhen = session.sendAutomaticallyWhen;
    init.onToolCall = async (args) => {
      const { toolName, toolCallId, input } = args.toolCall;
      const addOutput = chat.addToolOutput;
      try {
        const output = await session.executeToolCall(toolName, input);
        addOutput({ tool: toolName, toolCallId, output });
      } catch (err) {
        addOutput({
          tool: toolName,
          toolCallId,
          state: "output-error",
          errorText: err instanceof Error ? err.message : String(err)
        });
      }
    };
  }
  const chat = new ChatCtor(init);
  return {
    sendMessage: (text) => chat.sendMessage({ text }),
    regenerate: () => chat.regenerate(),
    stop: () => chat.stop(),
    clearError: () => chat.clearError(),
    setMessages: (next) => {
      state.messages = [...next];
    },
    getSnapshot: () => ({ messages: [...messages], status, error }),
    subscribe: (listener) => {
      listeners.add(listener);
      return () => listeners.delete(listener);
    },
    proposals: session.proposals,
    changeAnimator: session.changeAnimator,
    getLastFinish: session.getLastFinish
  };
}

// src/pptx/ai/server.ts
async function buildPptxAiTools(config = {}) {
  const sdk = await loadAiSdk();
  if (!sdk) {
    throw new Error('The optional "ai" SDK is not installed on the server.');
  }
  return buildToolSet(sdk, config, /* @__PURE__ */ new Map(), { withExecute: false });
}
function buildPptxAiSystemPrompt(options = {}) {
  return buildSystemPrompt(options);
}

Object.defineProperty(exports, "AI_CHANGE_ATTR", {
  enumerable: true,
  get: function () { return chunkKOT3DHPQ_cjs.AI_CHANGE_ATTR; }
});
Object.defineProperty(exports, "AI_TOOL_FLASH_MS", {
  enumerable: true,
  get: function () { return chunkKOT3DHPQ_cjs.AI_TOOL_FLASH_MS; }
});
Object.defineProperty(exports, "ProposalStore", {
  enumerable: true,
  get: function () { return chunkKOT3DHPQ_cjs.ProposalStore; }
});
Object.defineProperty(exports, "aiChangeAnimationCss", {
  enumerable: true,
  get: function () { return chunkKOT3DHPQ_cjs.aiChangeAnimationCss; }
});
Object.defineProperty(exports, "aiFixDirective", {
  enumerable: true,
  get: function () { return chunkKOT3DHPQ_cjs.aiFixDirective; }
});
Object.defineProperty(exports, "applyElementUpdate", {
  enumerable: true,
  get: function () { return chunkKOT3DHPQ_cjs.applyElementUpdate; }
});
Object.defineProperty(exports, "applyShapeStyleUpdate", {
  enumerable: true,
  get: function () { return chunkKOT3DHPQ_cjs.applyShapeStyleUpdate; }
});
Object.defineProperty(exports, "applyTextUpdate", {
  enumerable: true,
  get: function () { return chunkKOT3DHPQ_cjs.applyTextUpdate; }
});
Object.defineProperty(exports, "buildChatLogExport", {
  enumerable: true,
  get: function () { return chunkKOT3DHPQ_cjs.buildChatLogExport; }
});
Object.defineProperty(exports, "buildChatLogMarkdown", {
  enumerable: true,
  get: function () { return chunkKOT3DHPQ_cjs.buildChatLogMarkdown; }
});
Object.defineProperty(exports, "canAcceptAllProposals", {
  enumerable: true,
  get: function () { return chunkKOT3DHPQ_cjs.canAcceptAllProposals; }
});
Object.defineProperty(exports, "changeGhostStyle", {
  enumerable: true,
  get: function () { return chunkKOT3DHPQ_cjs.changeGhostStyle; }
});
Object.defineProperty(exports, "checkPptxAiBridgeReadsItsWrites", {
  enumerable: true,
  get: function () { return chunkKOT3DHPQ_cjs.checkPptxAiBridgeReadsItsWrites; }
});
Object.defineProperty(exports, "collectStoredChats", {
  enumerable: true,
  get: function () { return chunkKOT3DHPQ_cjs.collectStoredChats; }
});
Object.defineProperty(exports, "computeFocusTargets", {
  enumerable: true,
  get: function () { return chunkKOT3DHPQ_cjs.computeFocusTargets; }
});
Object.defineProperty(exports, "createAiChangeAnimator", {
  enumerable: true,
  get: function () { return chunkKOT3DHPQ_cjs.createAiChangeAnimator; }
});
Object.defineProperty(exports, "createAiChatHistoryController", {
  enumerable: true,
  get: function () { return chunkKOT3DHPQ_cjs.createAiChatHistoryController; }
});
Object.defineProperty(exports, "createPptxAiBridge", {
  enumerable: true,
  get: function () { return chunkKOT3DHPQ_cjs.createPptxAiBridge; }
});
Object.defineProperty(exports, "createPptxAiPanelController", {
  enumerable: true,
  get: function () { return chunkKOT3DHPQ_cjs.createPptxAiPanelController; }
});
Object.defineProperty(exports, "deckDataFieldChanged", {
  enumerable: true,
  get: function () { return chunkKOT3DHPQ_cjs.deckDataFieldChanged; }
});
Object.defineProperty(exports, "deckIdFromBridge", {
  enumerable: true,
  get: function () { return chunkKOT3DHPQ_cjs.deckIdFromBridge; }
});
Object.defineProperty(exports, "deriveChatTitle", {
  enumerable: true,
  get: function () { return chunkKOT3DHPQ_cjs.deriveChatTitle; }
});
Object.defineProperty(exports, "describeToolActivity", {
  enumerable: true,
  get: function () { return chunkKOT3DHPQ_cjs.describeToolActivity; }
});
Object.defineProperty(exports, "diffChangedElements", {
  enumerable: true,
  get: function () { return chunkKOT3DHPQ_cjs.diffChangedElements; }
});
Object.defineProperty(exports, "diffSlides", {
  enumerable: true,
  get: function () { return chunkKOT3DHPQ_cjs.diffSlides; }
});
Object.defineProperty(exports, "exportAiChatLogs", {
  enumerable: true,
  get: function () { return chunkKOT3DHPQ_cjs.exportAiChatLogs; }
});
Object.defineProperty(exports, "extractReadyToolCalls", {
  enumerable: true,
  get: function () { return chunkKOT3DHPQ_cjs.extractReadyToolCalls; }
});
Object.defineProperty(exports, "focusTargetChips", {
  enumerable: true,
  get: function () { return chunkKOT3DHPQ_cjs.focusTargetChips; }
});
Object.defineProperty(exports, "humanizeDiffLine", {
  enumerable: true,
  get: function () { return chunkKOT3DHPQ_cjs.humanizeDiffLine; }
});
Object.defineProperty(exports, "isAiFocusPinned", {
  enumerable: true,
  get: function () { return chunkKOT3DHPQ_cjs.isAiFocusPinned; }
});
Object.defineProperty(exports, "isTwoTableFocus", {
  enumerable: true,
  get: function () { return chunkKOT3DHPQ_cjs.isTwoTableFocus; }
});
Object.defineProperty(exports, "mergeTablesDirective", {
  enumerable: true,
  get: function () { return chunkKOT3DHPQ_cjs.mergeTablesDirective; }
});
Object.defineProperty(exports, "newChatId", {
  enumerable: true,
  get: function () { return chunkKOT3DHPQ_cjs.newChatId; }
});
Object.defineProperty(exports, "pptxAiDeckTitle", {
  enumerable: true,
  get: function () { return chunkKOT3DHPQ_cjs.pptxAiDeckTitle; }
});
Object.defineProperty(exports, "resolveAiEffectiveTargets", {
  enumerable: true,
  get: function () { return chunkKOT3DHPQ_cjs.resolveAiEffectiveTargets; }
});
Object.defineProperty(exports, "resolveChangeAnimationConfig", {
  enumerable: true,
  get: function () { return chunkKOT3DHPQ_cjs.resolveChangeAnimationConfig; }
});
Object.defineProperty(exports, "summarizeToolArgs", {
  enumerable: true,
  get: function () { return chunkKOT3DHPQ_cjs.summarizeToolArgs; }
});
Object.defineProperty(exports, "toLogChat", {
  enumerable: true,
  get: function () { return chunkKOT3DHPQ_cjs.toLogChat; }
});
Object.defineProperty(exports, "toRenderableParts", {
  enumerable: true,
  get: function () { return chunkKOT3DHPQ_cjs.toRenderableParts; }
});
Object.defineProperty(exports, "toolCallLine", {
  enumerable: true,
  get: function () { return chunkKOT3DHPQ_cjs.toolCallLine; }
});
Object.defineProperty(exports, "toolCanvasTarget", {
  enumerable: true,
  get: function () { return chunkKOT3DHPQ_cjs.toolCanvasTarget; }
});
Object.defineProperty(exports, "toolLabel", {
  enumerable: true,
  get: function () { return chunkKOT3DHPQ_cjs.toolLabel; }
});
Object.defineProperty(exports, "createChatHistoryStore", {
  enumerable: true,
  get: function () { return chunkA5MANNJR_cjs.createChatHistoryStore; }
});
Object.defineProperty(exports, "createAiAssistantRegistry", {
  enumerable: true,
  get: function () { return chunk3RIGT7H6_cjs.createAiAssistantRegistry; }
});
Object.defineProperty(exports, "mergeTableElements", {
  enumerable: true,
  get: function () { return tableMerge.mergeTableElements; }
});
exports.BASE_SYSTEM_PROMPT = BASE_SYSTEM_PROMPT;
exports.BESPOKE_TOOL_ENTRIES = BESPOKE_TOOL_ENTRIES;
exports.DEFAULT_RUN_LIMITS = DEFAULT_RUN_LIMITS;
exports.MCP_TOOL_ENTRIES = MCP_TOOL_ENTRIES;
exports.RunLimitError = RunLimitError;
exports.allToolNames = allToolNames;
exports.buildDeckContext = buildDeckContext;
exports.buildDeckOutline = buildDeckOutline;
exports.buildFocusedTargetsContext = buildFocusedTargetsContext;
exports.buildPptxAiSystemPrompt = buildPptxAiSystemPrompt;
exports.buildPptxAiTools = buildPptxAiTools;
exports.buildSlideMarkdown = buildSlideMarkdown;
exports.buildSystemPrompt = buildSystemPrompt;
exports.buildToolExecutors = buildToolExecutors;
exports.buildToolSet = buildToolSet;
exports.clampToTokenBudget = clampToTokenBudget;
exports.createAiChatSession = createAiChatSession;
exports.createVanillaChat = createVanillaChat;
exports.enabledToolNames = enabledToolNames;
exports.estimateTokens = estimateTokens;
exports.isAiAvailable = isAiAvailable;
exports.loadAiSdk = loadAiSdk;
exports.requireElement = requireElement;
exports.requireSlide = requireSlide;
exports.resetAiSdkCache = resetAiSdkCache;
exports.resolveChatTransport = resolveChatTransport;
exports.routeWrite = routeWrite;
exports.runSharedTool = runSharedTool;
exports.slideTitle = slideTitle;
