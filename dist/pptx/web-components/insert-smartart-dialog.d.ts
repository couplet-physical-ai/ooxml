import type { SmartArtLayout } from 'ooxml-core/pptx';
import type { OfficeSmartArtPreview } from '../../smartart/smartart-picker.js';
import type { InsertDialogTranslate } from '../../dialog/insert-dialog-frame.js';
/** What Insert hands the host: the layout and the node texts to seed it with. */
export interface InsertSmartArtDialogDetail {
    layout: SmartArtLayout;
    items: string[];
}
export type InsertSmartArtDialogInsertEvent = CustomEvent<InsertSmartArtDialogDetail>;
export interface PptxUiInsertSmartArtDialogElement extends HTMLElement {
    open: boolean;
    translateLabel: InsertDialogTranslate | undefined;
    /** Replaces the live previews (tests, or a host that draws its own). */
    drawPreview: OfficeSmartArtPreview | undefined;
}
/**
 * `pptx-ui-insert-smartart-dialog`: PowerPoint's Insert SmartArt dialog, the shared
 * `office-ui-smartart-picker` (categories, layout gallery, description pane and the node texts)
 * in the shared dialog. Tiles start as layout-family drawings and switch to live renders of the
 * diagram each preset inserts once the slide renderer has loaded (on first open). Controlled: the
 * host sets `open` (and `translateLabel`); Insert, a double click or Enter on a tile emits
 * `insert-smartart` with {@link InsertSmartArtDialogDetail}, and every close emits
 * `dialog-close` so the host clears its open state. The host inserts the diagram.
 */
export declare function definePptxInsertSmartArtDialog(registry: CustomElementRegistry): void;
//# sourceMappingURL=insert-smartart-dialog.d.ts.map