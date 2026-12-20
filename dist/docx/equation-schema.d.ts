import type { NodeSpec } from 'prosemirror-model';
/**
 * Native MathML display, empty arguments shown as placeholders. The OMML stays in the atom for
 * saving; selecting the equation opens the equation editor (`equation-editing.ts`).
 */
export declare function equationDom(omml: string, display: boolean): HTMLElement;
export declare const equationNodeSpec: NodeSpec;
