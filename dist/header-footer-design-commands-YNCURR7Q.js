import { headerFooterDesignBlocks, fieldProperties } from 'ooxml-core/docx';

// src/docx/header-footer-design-commands.ts
function withHeaderFooterDesign(tools, model, kind, design, newId, sectionIndex = 0, slot = "default", labels) {
  let { enableSlot, nextPartName, withSlot } = tools, base = enableSlot(model, sectionIndex, slot), blocks = headerFooterDesignBlocks(design, {
    newId,
    contentWidthTwips: Math.round(
      (base.page.width - base.page.marginLeft - base.page.marginRight) * 15
    ),
    properties: fieldProperties(base),
    ...labels ? { labels } : {}
  });
  return withSlot(
    base,
    kind,
    (existing) => ({
      ...existing,
      partName: existing?.partName ?? nextPartName(base, kind),
      blocks
    }),
    sectionIndex,
    slot
  );
}
function withoutHeaderFooter(tools, model, kind, sectionIndex = 0) {
  let sections = tools.sectionsOf(model);
  return sections[sectionIndex]?.[kind] ? {
    ...model,
    sections: sections.map((section, index) => {
      if (index !== sectionIndex) return section;
      let { [kind]: _removed, ...rest } = section;
      return rest;
    })
  } : model;
}

export { withHeaderFooterDesign, withoutHeaderFooter };
