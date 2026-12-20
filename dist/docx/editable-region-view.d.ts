import type { DocumentProtection } from 'ooxml-core/docx';
import { Plugin } from 'prosemirror-state';
/** Highlights the ranges the current user may edit while an editing restriction is enforced. */
export declare function editableRegionViewPlugin(protection: () => DocumentProtection | undefined, user: () => string, enabled?: () => boolean): Plugin;
