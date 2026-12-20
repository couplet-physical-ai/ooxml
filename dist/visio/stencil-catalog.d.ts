import { type VisioBasicOutline, type VisioOutlineShape } from 'ooxml-core/visio';
export interface Master {
    id: string;
    name: string;
    /** Preview outline in a 24x24 box (static application geometry). */
    path: string;
    /** Default size in inches when dropped. */
    size: {
        width: number;
        height: number;
    };
    /** A drawn preview that replaces `path` (a master of the drawing's own stencil). */
    draw?: () => SVGElement | undefined;
    /** Why the master cannot be dropped; it is listed disabled with this reason. */
    unsupported?: string;
}
export interface Stencil {
    id: string;
    name: string;
    masters: readonly Master[];
}
/** How the core creates a master: a native ellipse, or a core outline. */
export type MasterCreation = {
    kind: 'ellipse';
} | {
    kind: 'rectangle';
    shape: VisioOutlineShape;
};
/** Visio's Basic Shapes stencil, in Visio's order. */
export declare const BASIC_SHAPES: readonly Master[];
export declare const BASIC_STENCIL_ID = "basic";
/** A preview path for a core outline (or a native ellipse) drawn at its drop proportions. */
export declare function outlinePreviewPath(outline: VisioBasicOutline | 'ellipse', size: {
    width: number;
    height: number;
}): string;
/** Basic Shapes, then the built-in stencils More Shapes can open, with generated previews. */
export declare const STENCILS: readonly Stencil[];
/** The master and its stencil for a master id, or nothing for an unknown id. */
export declare function findMaster(id: string): {
    stencil: Stencil;
    master: Master;
} | undefined;
/** Default size and creation of a stencil master, or nothing for an unknown id. */
export declare function masterCreation(id: string): {
    size: {
        width: number;
        height: number;
    };
    create: MasterCreation;
} | undefined;
