import { Plugin } from 'prosemirror-state';
import { type AutoCorrectOptions, type DocumentModel } from 'ooxml-core/docx';
export declare function autoCorrectPlugin(getModel: () => DocumentModel, getOptions?: () => AutoCorrectOptions | undefined): Plugin;
