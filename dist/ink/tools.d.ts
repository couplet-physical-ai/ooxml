import { type InkTools } from 'ooxml-core/drawingml';
/** Loads the core's ink geometry, recognition and replay timing once (a lazy chunk). */
export declare function loadTools(): Promise<InkTools>;
/** The loaded ink tools; the drawing surfaces load them before they exist. */
export declare function inkTools(): InkTools;
