/**
 * placeholder-prompt.ts: whether an empty inherited placeholder's greyed-out
 * hint text ("Click to add title") should be shown, and how.
 *
 * Core resolves `element.promptText` for every empty placeholder regardless of
 * where the deck is being rendered, because the prompt is inheritance metadata,
 * not a viewer concern. Only the editor stage is meant to show it: PowerPoint
 * never prints or presents a placeholder hint, and a viewer that reused its
 * editor renderer for Present Mode leaked the hint onto the audience screen.
 * This module is the one place that decides "show it here or not", so every
 * binding's editor, present, export and thumbnail surfaces agree.
 *
 * Framework-agnostic: no React, Vue, Angular, Svelte or DOM imports.
 */
import type { PptxElement } from 'ooxml-core/pptx';
/**
 * The surfaces a slide can be rendered onto. Only `'edit'` ever shows a
 * placeholder prompt:
 * - `'present'`: Present Mode / slide show playback. The audience must never
 *   see an authoring hint.
 * - `'export'`: PNG/PDF/video export and print. The rendered output must match
 *   what an audience (or a printed handout) would see.
 * - `'thumbnail'`: the slide sorter / navigator rail. A blank placeholder in
 *   the thumbnail matches the blank placeholder the export produces.
 */
export type PlaceholderPromptMode = 'edit' | 'present' | 'export' | 'thumbnail';
/** The prompt text to render and the muted style to render it with. */
export interface PlaceholderPromptDescriptor {
    readonly text: string;
    readonly style: Readonly<Record<string, string>>;
}
/**
 * Decide whether to show an element's inherited placeholder prompt, and with
 * what text/style, for the given render surface.
 *
 * Returns `null`:
 * - outside `'edit'` mode (Present, export, thumbnail never show the hint);
 * - when the element has no text properties at all;
 * - when the element already has real text (the hint would be redundant and,
 *   worse, would render underneath or instead of the user's own content);
 * - when core resolved no `promptText` for this element (not an empty
 *   inherited placeholder).
 */
export declare function placeholderPromptDescriptor(element: PptxElement, mode: PlaceholderPromptMode): PlaceholderPromptDescriptor | null;
//# sourceMappingURL=placeholder-prompt.d.ts.map