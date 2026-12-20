import { type KeyTipTarget } from '../controls.js';
/**
 * KeyTips for the visible controls of `panel`: Word's own where this ribbon has the same command,
 * otherwise two letters from the label (see `assignKeyTips`).
 */
export declare function collectKeyTips(panel: HTMLElement): KeyTipTarget[];
/**
 * Shows badges over the controls of `panel` and runs the one whose letters are typed. Escape (or a
 * key with no match) ends it; `onDone` runs after any end. Returns a function that stops it.
 */
export declare function showCommandTips(root: HTMLElement, panel: HTMLElement, onDone: () => void): () => void;
