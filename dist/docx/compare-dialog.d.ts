import type { EditorCore } from './editor-core.js';
/** Compare operates on copies. The host may open the resulting DOCX in a separate editing
 * session. By default the browser downloads it, keeping even unsaved edits in the source. */
export declare function openCompareDialog(core: EditorCore): void;
