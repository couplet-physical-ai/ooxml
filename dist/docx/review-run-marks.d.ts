import { Plugin } from 'prosemirror-state';
import type { ReviewDisplayMode } from 'ooxml-core/docx';
/**
 * In Original mode, direct marks keep their document identity but defer their appearance to
 * run-style decorations. Neutralizing outer marks prevents underline, highlight and script
 * positioning from leaking into a prior-properties decoration nested inside them.
 */
export declare function reviewRunMarksPlugin(getMode: () => ReviewDisplayMode): Plugin;
