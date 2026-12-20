import { sectionsOf } from './chunk-PHLBU5RE.js';

// src/docx/header-footer-commands.ts
var counter = 0, newHeaderFooterId = () => `hf-${Date.now().toString(36)}-${(counter++).toString(36)}`;
function nextPartName(model, kind) {
  let stem = kind === "headers" ? "header" : "footer", highest = 0;
  for (let section of model.sections ?? [])
    for (let content of Object.values(section[kind] ?? {})) {
      let match = new RegExp(`^word/${stem}(\\d+)\\.xml$`).exec(content?.partName ?? "");
      match?.[1] && (highest = Math.max(highest, Number(match[1])));
    }
  return `word/${stem}${highest + 1}.xml`;
}
function pageNumberParagraph(id, align, style = "plain") {
  return {
    type: "paragraph",
    id,
    align,
    runs: style === "plain" ? [{ text: "1", field: { instr: " PAGE ", simple: true } }] : [
      { text: "Page " },
      { text: "1", field: { instr: " PAGE ", simple: true } },
      { text: " of " },
      { text: "1", field: { instr: " NUMPAGES ", simple: true } }
    ]
  };
}
var hasPageField = (paragraph) => paragraph.runs.some(
  (run) => /\bPAGE\b/i.test(run.field?.instr ?? "") || /\bPAGE\b/i.test(run.fieldCode ?? "")
);
function enableSlot(model, sectionIndex, slot) {
  let sections = sectionsOf(model);
  return slot === "first" && !sections[sectionIndex]?.titlePage ? {
    ...model,
    sections: sections.map(
      (section, index) => index === sectionIndex ? { ...section, titlePage: true } : section
    )
  } : slot === "even" && !model.evenAndOddHeaders ? { ...model, sections, evenAndOddHeaders: true } : model.sections ? model : { ...model, sections };
}
function withSlot(model, kind, change, sectionIndex, slot, inherit = false) {
  let owner = sectionIndex, source = sectionsOf(model);
  if (inherit) {
    let defines = (index) => !!source[index]?.[kind]?.[slot];
    for (; owner > 0 && !defines(owner); ) owner--;
  }
  let existing = source[owner]?.[kind]?.[slot];
  existing || (owner = sectionIndex);
  let next = change(existing), sections = sectionsOf(model).map((section, index) => index !== owner ? section : { ...section, [kind]: { ...section[kind], [slot]: next } });
  return !existing?.partName || next.partName !== existing.partName ? { ...model, sections } : {
    ...model,
    sections: sections.map(
      (section) => section[kind] ? {
        ...section,
        [kind]: Object.fromEntries(
          Object.entries(section[kind] ?? {}).map(([slot2, content]) => [
            slot2,
            content?.partName === existing.partName ? { ...content, blocks: structuredClone(next.blocks) } : content
          ])
        )
      } : section
    )
  };
}
function withPageNumber(model, position, align, newId, sectionIndex = 0, style, slot = "default") {
  let kind = position === "top" ? "headers" : "footers", base = enableSlot(model, sectionIndex, slot);
  return withSlot(
    base,
    kind,
    (existing) => {
      if (!existing)
        return {
          partName: nextPartName(base, kind),
          blocks: [pageNumberParagraph(newId(), align, style)]
        };
      let blocks = existing.blocks.map((block) => structuredClone(block)), page = blocks.find(
        (block) => block.type === "paragraph" && hasPageField(block)
      );
      if (page) {
        page.align = align;
        let simpleNumber = page.runs.every(
          (run) => run.field?.simple && /^(PAGE|NUMPAGES)$/i.test(run.field.instr.trim()) || !run.field && !run.fieldCode && !run.fieldChar && ["Page ", " of "].includes(run.text)
        );
        style && simpleNumber ? page.runs = pageNumberParagraph(page.id, align, style).runs : style === "pageOfTotal" && !page.runs.some((run) => /\bNUMPAGES\b/i.test(run.field?.instr ?? run.fieldCode ?? "")) && page.runs.push(
          { text: " of " },
          { text: "1", field: { instr: " NUMPAGES ", simple: true } }
        );
      } else blocks.push(pageNumberParagraph(newId(), align, style));
      return { ...existing, blocks };
    },
    sectionIndex,
    slot,
    true
  );
}
function withBlankHeaderFooter(model, kind, newId, sectionIndex = 0, slot = "default") {
  let base = enableSlot(model, sectionIndex, slot);
  return base.sections?.[sectionIndex]?.[kind]?.[slot] ? base : withSlot(
    base,
    kind,
    () => ({
      partName: nextPartName(base, kind),
      blocks: [{ type: "paragraph", id: newId(), runs: [] }]
    }),
    sectionIndex,
    slot
  );
}

// src/docx/watermark-commands.ts
var SLOTS = ["default", "first", "even"], isWatermark = (run) => !!(run.image?.watermark || run.image?.pictureWatermark), isPictureWatermark = (spec) => spec?.kind === "picture";
function currentWatermark(model) {
  for (let section of model.sections ?? [])
    for (let content of Object.values(section.headers ?? {}))
      for (let block of content?.blocks ?? [])
        if (block.type === "paragraph")
          for (let run of block.runs) {
            let spec = run.image?.watermark ?? run.image?.pictureWatermark;
            if (spec) return spec;
          }
}
function watermarkImage(spec) {
  return isPictureWatermark(spec) ? {
    relId: "",
    partName: spec.partName,
    contentType: spec.contentType,
    widthPx: 0,
    heightPx: 0,
    unsupported: "Watermark",
    pictureWatermark: spec
  } : {
    relId: "",
    partName: "",
    contentType: "application/octet-stream",
    widthPx: 0,
    heightPx: 0,
    unsupported: "Watermark",
    watermark: spec
  };
}
function withWatermarkRun(blocks, spec, newId) {
  let next = structuredClone(blocks).map(
    (block) => block.type === "paragraph" ? { ...block, runs: block.runs.filter((run2) => !isWatermark(run2)) } : block
  );
  if (!spec) return next;
  let run = { text: "", image: watermarkImage(spec) }, index = next.findIndex((block) => block.type === "paragraph");
  if (index < 0) return [{ type: "paragraph", id: newId(), runs: [run] }, ...next];
  let paragraph = next[index];
  return next[index] = { ...paragraph, runs: [run, ...paragraph.runs] }, next;
}
function withWatermark(model, spec, newId) {
  let base = model;
  spec && !sectionsOf(base)[0]?.headers?.default && (base = withBlankHeaderFooter(base, "headers", newId, 0, "default"));
  let updated = /* @__PURE__ */ new Map(), change = (content) => {
    let key = content.partName ?? "";
    return key ? (updated.has(key) || updated.set(key, withWatermarkRun(content.blocks, spec, newId)), { ...content, blocks: structuredClone(updated.get(key)) }) : { ...content, blocks: withWatermarkRun(content.blocks, spec, newId) };
  };
  return {
    ...base,
    sections: sectionsOf(base).map((section) => {
      if (!section.headers) return section;
      let headers = { ...section.headers };
      for (let slot of SLOTS) {
        let content = headers[slot];
        content && (headers[slot] = change(content));
      }
      return { ...section, headers };
    })
  };
}

export { currentWatermark, enableSlot, isPictureWatermark, newHeaderFooterId, nextPartName, withBlankHeaderFooter, withPageNumber, withSlot, withWatermark };
