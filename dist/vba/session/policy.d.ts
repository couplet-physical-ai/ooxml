/**
 * The rules a macro session decides by, as pure functions over the project model: what the trust
 * bar says, which procedures run when content is enabled, and which application class each
 * document module stands for. No DOM, no runtime. Everything here works on locked projects too
 * (their source is not shown, but Office still runs their open events once content is enabled).
 */
import { type VbaHostProduct, type VbaProjectModel, type VbaProjectRead, type VbaRunnableModule } from 'ooxml-core/vba';
import type { VbaTranslate } from '../strings/index.js';
import type { VbaTrustModel } from '../types.js';
/** One thing a session runs when the user enables content. */
export type VbaOpenAction = {
    readonly kind: 'event';
    readonly module: string;
    readonly event: string;
    readonly label: string;
} | {
    readonly kind: 'macro';
    readonly name: string;
    readonly label: string;
};
/**
 * The application class a document module extends (`Workbook` for `ThisWorkbook`), which is what
 * its event handlers are named after (`Workbook_Open`). Undefined for a module the product has no
 * class for (PowerPoint has no document modules).
 */
export declare function documentClassOf(product: VbaHostProduct, module: VbaRunnableModule): string | undefined;
/**
 * What runs when the user enables content, in the order Office runs it: the document's open
 * event (`Workbook_Open`, `Document_Open`, Visio's `Document_DocumentOpened`), then the open auto
 * macros of standard modules (`Auto_Open`; Word's `AutoOpen`, or `Main` in a module named
 * `AutoOpen`). PowerPoint runs nothing as a presentation opens.
 */
export declare function openActions(product: VbaHostProduct, project: VbaProjectModel): VbaOpenAction[];
/** The trust bar for a project as read (none for a file without one). */
export declare function trustModelOf(read: VbaProjectRead, product: VbaHostProduct, t: VbaTranslate): VbaTrustModel | null;
