/**
 * KeyTips (Alt or F10): badges over the tabs, then over the chosen tab's commands; typing the
 * letters runs the control. Excel's own keys where this ribbon has the same command, otherwise
 * two letters from the label, never the prefix of another. Ported from docx-viewer's
 * ribbon-keytips.ts and ribbon-behavior.ts.
 */
import { type KeyTipTarget as Target } from '../../controls.js';
/** Tips for the visible controls of `panel`. */
export declare function collectKeyTips(panel: HTMLElement): Target[];
/** Level one: tab badges; picking a tab opens it and shows its command badges (level two). */
export declare function showTabKeyTips(root: HTMLElement, select: (id: string) => void): void;
export declare function hideKeyTips(): void;
