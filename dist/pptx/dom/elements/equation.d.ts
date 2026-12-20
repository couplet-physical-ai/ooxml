import { hasTextProperties } from 'ooxml-core/pptx';
import type { ElementRenderContext } from '../types.js';
/**
 * Render a PURE equation box (OMML and nothing else) as browser-native MathML,
 * centred in the shape.
 *
 * A body that MIXES prose with an inline `m:oMath` returns null and falls
 * through to the ordinary paragraph path, where shared emits the equation as a
 * run in its authored position. Coming here dropped every word around it.
 */
export declare function renderEquations(element: Parameters<typeof hasTextProperties>[0], context: ElementRenderContext): HTMLElement | null;
//# sourceMappingURL=equation.d.ts.map