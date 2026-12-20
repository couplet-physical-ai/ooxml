import type { VisioStencilEdit } from 'ooxml-core/visio';
import { type StencilFiles } from './stencil-files.js';
type Translate = (text: string) => string;
export type StencilAction = {
    type: 'new';
} | {
    type: 'collect';
    draft: () => VisioStencilEdit;
} | {
    type: 'save' | 'undo';
    stencil: string;
} | {
    type: 'add-selection';
    stencil: string;
    draft: (name: string) => VisioStencilEdit;
} | {
    type: 'rename' | 'edit' | 'delete';
    stencil: string;
    master: string;
};
export declare function runStencilAction(pane: HTMLElement, files: StencilFiles, action: StencilAction, t: Translate, update: (id: string) => void): Promise<void>;
export {};
