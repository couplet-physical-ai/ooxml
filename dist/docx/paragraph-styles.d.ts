import { Plugin } from 'prosemirror-state';
import { type DocumentModel } from 'ooxml-core/docx';
import type { ReviewDisplayMode } from './review-display.js';
/** Derived display formatting stays out of document attributes and collaboration steps. */
export declare function paragraphStylesPlugin(getModel: () => DocumentModel, getMode?: () => ReviewDisplayMode, pictureUrl?: (partName: string, contentType: string) => string | undefined): Plugin<any>;
export { resetStylePicker, syncStylePicker } from './styles-group.js';
