/**
 * Deck-as-JSON export helper shared by every binding's "Export as JSON"
 * backstage card. All of the actual serialization lives in core
 * (`PptxJsonConverter`); this module only assembles the download filename and
 * hands the JSON text to the shared blob-download helper, so each binding's
 * wiring stays a one-liner.
 */
import type { PptxData } from 'ooxml-core/pptx';
/**
 * Derive the download name for a deck-JSON export from the source file name:
 * `deck.pptx` becomes `deck.json`, a missing name becomes `presentation.json`.
 *
 * The stem comes from the shared extension list rather than a local copy of
 * it: a private list here missed legacy binary `.ppt`, so a deck opened from
 * `report.ppt` exported as `report.ppt.json`.
 */
export declare function deckJsonFileName(sourceName?: string | null): string;
/** Build the serialized `pptx-viewer-json` text for a deck. */
export declare function buildDeckJson(data: PptxData): string;
/**
 * Serialize the deck to `pptx-viewer-json` and trigger a browser download.
 * Returns the filename that was used.
 */
export declare function exportDeckJson(data: PptxData, sourceName?: string | null): string;
//# sourceMappingURL=deck-json.d.ts.map