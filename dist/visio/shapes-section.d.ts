import { type Stencil } from './stencil-catalog.js';
export declare function createStencilSection(doc: Document, { stencil, name, open, editable, omitted, t, }: {
    stencil: Stencil;
    name: string;
    open: boolean;
    editable: boolean;
    omitted: number;
    t: (text: string) => string;
}): HTMLElement;
