/**
 * notes-print.ts: framework-agnostic "Print speaker notes" document builder.
 *
 * Ported from React's `NotesPrintDialog.handlePrint`. Builds the full HTML
 * document string (one page per slide: header, placeholder thumbnail, bulleted
 * /numbered/indented notes) that each binding writes into a hidden print
 * iframe or a `window.open` document before calling `print()`.
 */
import type { PptxSlide, PptxTextStyleLevels } from 'ooxml-core/pptx';
/**
 * Build the printable notes document for every slide.
 *
 * @param slides    the presentation slides, in order.
 * @param slideLabel maps a 1-based slide number to its display label, so the
 *                   caller can localise "Slide N" / "Folie N" / etc.
 * @param notesStyle the deck's notes master `<p:notesStyle>` (`PptxData.
 *                   notesMaster.notesStyle`), when available. Its level-0
 *                   font size/family/colour become the printed notes-text
 *                   defaults instead of a hardcoded 12px look; absent decks
 *                   keep the previous fallback exactly.
 */
export declare function buildNotesPrintHtml(slides: PptxSlide[], slideLabel: (slideNumber: number) => string, notesStyle?: PptxTextStyleLevels): string;
//# sourceMappingURL=notes-print.d.ts.map