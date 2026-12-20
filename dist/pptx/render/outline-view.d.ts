/**
 * PowerPoint's Outline view, as a framework-agnostic model of the deck's text.
 *
 * Outline view shows a deck as an indented text document: one line per slide
 * title at the far left, that slide's body text indented beneath it. It is the
 * fastest way to draft or restructure a deck, and no binding shipped it.
 *
 * This module owns the READ half (deck -> rows) plus the paragraph read/write
 * primitives the edit half builds on. `outline-view-edit` owns the WRITE half.
 * Both are pure: the bindings own the markup and the event listeners, and own
 * no rule about what a row is or what Tab does.
 *
 * Three decisions are worth stating up front, because they are the ones a
 * reader will otherwise assume were oversights:
 *
 * 1. **Placeholders first, then a fallback.** PowerPoint's outline shows only
 *    placeholder text, and free text boxes never appear. Applying that alone
 *    here would blank the outline for the many decks (and every deck this repo
 *    hand-authors as a fixture) that carry no `<p:ph>` at all, which reads as a
 *    broken feature rather than as fidelity. So placeholders win when present,
 *    and a slide with none falls back to its text-bearing elements in document
 *    order. See {@link resolveSlideOutlineElements}.
 * 2. **A slide always contributes at least one row.** A slide with no title
 *    placeholder, or no text whatsoever, still gets a title row (with a null
 *    `elementId`). Without it the outline silently hides slides, and hiding a
 *    slide from the view whose entire job is to show the deck's structure is
 *    the worst failure this feature has.
 * 3. **A row is one (element, paragraph) pair**, keyed by ids rather than by
 *    position, so a key survives an edit that inserts a slide above it.
 *
 * @module render/outline-view
 */
import type { PptxElement, PptxSlide, TextSegment } from 'ooxml-core/pptx';
/**
 * Marks the outline-view root in every binding.
 *
 * A neutral data attribute rather than a class or a test id, for the same
 * reason `READING_VIEW_ATTR` is one: `e2e/` addresses all five viewers through
 * one selector, and a class name is a styling decision each binding may make
 * differently.
 */
export declare const OUTLINE_VIEW_ATTR = "data-pptx-outline-view";
/** Marks one editable outline line. Its value is the row's {@link OutlineRow.key}. */
export declare const OUTLINE_ROW_ATTR = "data-pptx-outline-row";
/** Marks a row's slide number, so a binding can group rows per slide. */
export declare const OUTLINE_SLIDE_ATTR = "data-pptx-outline-slide";
/** Marks a row's outline level, so styling and tests read it without parsing CSS. */
export declare const OUTLINE_LEVEL_ATTR = "data-pptx-outline-level";
/** Whether a row carries the slide's title or one of its body lines. */
export type OutlineRowKind = 'title' | 'body';
/** One editable line of the outline. */
export interface OutlineRow {
    /**
     * Stable identity of the row: slide id, element id and paragraph index.
     *
     * Deliberately NOT the slide index: inserting a slide above this one must
     * not move a caret that is sitting in a row further down.
     */
    key: string;
    /** Zero-based position of the row's slide in the deck. */
    slideIndex: number;
    slideId: string;
    kind: OutlineRowKind;
    /**
     * Element the row's text lives in, or `null` for the synthetic title row of
     * a slide that has no text at all. Typing into a null-element row creates
     * the element (see `applyOutlineEdit`).
     */
    elementId: string | null;
    /** Zero-based paragraph index within {@link elementId}. */
    paragraphIndex: number;
    /**
     * Indent level as the outline shows it: `0` for a title, `1..9` for body
     * text. Body level `n` is the authored `a:pPr/@lvl` of `n - 1`, which is why
     * a top-level bullet is level 1 and not level 0: in the outline the title
     * occupies the leftmost column.
     */
    level: number;
    text: string;
}
/** A paragraph as the outline reads and writes it. */
export interface OutlinePara {
    text: string;
    /** Raw `a:pPr/@lvl`: 0 for a top-level paragraph, 1-8 nested. */
    level: number;
}
/** Highest `a:pPr/@lvl` OOXML allows (ECMA-376 CT_TextParagraphProperties). */
export declare const MAX_PARAGRAPH_LEVEL = 8;
/** Name given to a title element the outline creates for a slide that lacked one. */
export declare const OUTLINE_TITLE_ELEMENT_NAME = "Title";
/** The title element and the body elements a slide contributes to the outline. */
export interface SlideOutlineElements {
    /** Title element, or `null` when the slide has no text to title it with. */
    title: PptxElement | null;
    body: PptxElement[];
}
/**
 * Decide which of a slide's elements the outline reads.
 *
 * Placeholder-bearing slides resolve exactly as PowerPoint does: the
 * title/ctrTitle placeholder titles the slide and the remaining content
 * placeholders supply the body, with header/footer/date/slide-number chrome
 * excluded. A slide with no usable placeholder falls back to its text-bearing
 * elements in document order, first as the title and the rest as body: see the
 * module docstring for why the strict rule alone was not shippable here.
 *
 * A slide that has never had a title also matches an element NAMED `Title`,
 * which is what {@link OUTLINE_TITLE_ELEMENT_NAME} stamps on the element the
 * outline creates when someone types into an empty title row. Without that the
 * newly created title would be re-read as body text on the very next render.
 */
export declare function resolveSlideOutlineElements(slide: Partial<Pick<PptxSlide, 'elements'>>): SlideOutlineElements;
/** One paragraph's segments, split into its display bullet marker and its runs. */
export interface ParagraphGroup {
    /** The core-inserted display marker segment, when the paragraph has one. */
    marker?: TextSegment;
    /** Everything else: the paragraph's actual runs. */
    content: TextSegment[];
}
/**
 * Split an element's segments into paragraph groups.
 *
 * Falls back to splitting `element.text` when the element carries no segments
 * (SDK-built and freshly inserted elements), so every downstream helper can
 * assume groups exist and none of them has to special-case a bare string.
 */
export declare function groupElementParagraphs(element: PptxElement): ParagraphGroup[];
/**
 * Plain text of one paragraph group.
 *
 * A soft line break (`a:br`) becomes a single space rather than a newline: an
 * outline row is one line, and emitting "\n" here would make the row's text
 * indistinguishable from a paragraph break and silently convert the soft break
 * into a hard one the first time the row was written back.
 */
export declare function paragraphGroupText(group: ParagraphGroup): string;
/**
 * Read an element's paragraphs as the outline sees them.
 *
 * Trailing empty paragraphs are dropped, matching `buildParagraphs`: both the
 * load path and the edit-remap path leave a separator behind, and showing an
 * always-blank last row under every block would double the outline's length
 * with lines the deck never draws.
 */
export declare function readElementParagraphs(element: PptxElement): OutlinePara[];
/** Build a row key from the parts that identify it. */
export declare function outlineRowKey(slideId: string, elementId: string | null, paragraphIndex: number): string;
/**
 * Build the whole deck's outline.
 *
 * Every slide contributes at least one row even when it holds no text: see the
 * module docstring, decision 2.
 */
export declare function buildOutline(slides: readonly PptxSlide[]): OutlineRow[];
/** Find a row by key, or `undefined`. */
export declare function findOutlineRow(rows: readonly OutlineRow[], key: string): OutlineRow | undefined;
//# sourceMappingURL=outline-view.d.ts.map