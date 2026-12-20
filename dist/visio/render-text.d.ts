import type { VisioText } from 'ooxml-core/visio';
import type { TextLayoutBudget } from './text-layout.js';
/** Browser-font layout is approximate until compared with the licensed Visio reference corpus. */
export declare function renderText(text: VisioText, warnings: Set<string>, budget?: TextLayoutBudget): SVGGElement;
