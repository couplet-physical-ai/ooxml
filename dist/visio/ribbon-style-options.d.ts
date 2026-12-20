import type { CommandSpec } from './ribbon-parts.js';
/**
 * The commands under the colour grid of Home > Fill and Line (`colorGrid` supplies the colours,
 * No Fill or No Line and More Colors): line weight and pattern, and the paint options dialog.
 */
export declare function paintOptions(target: 'fill' | 'line'): CommandSpec[];
