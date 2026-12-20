import type { GridView } from './grid-view.js';
/** How long a peer's name tag stays after their selection last moved. */
export declare const REMOTE_TAG_MS = 2500;
/** Adds the remote-selection layer to every quadrant; returns the remover. */
export declare function installRemoteSelections(view: GridView): () => void;
