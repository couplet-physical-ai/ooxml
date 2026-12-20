import type { TextSegment } from 'ooxml-core/pptx';
import type { InlineListSeed } from './inline-list-types.js';
/** Paint a command's full run style, including removal of previous declarations. */
export declare function paintInlineListRun(seed: InlineListSeed, wrapper: HTMLElement, segment: TextSegment, fontScale: number): void;
/** A decoration propagates through descendants, unlike inherited font weight. */
export declare function sharedTextDecorationAncestors(node: Text, root: HTMLElement, decoration: 'underline' | 'line-through'): HTMLElement[];
/** Clearing a single-text wrapper leaves no unaffected sibling to repaint. */
export declare function clearSingleTextDecoration(node: Text, blockRoot: HTMLElement): void;
//# sourceMappingURL=inline-list-format-style.d.ts.map