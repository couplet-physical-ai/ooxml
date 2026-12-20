import type { VisioShape } from 'ooxml-core/visio';
import type { ForeignVectorBudget } from 'ooxml-core/visio/ui';
/** Core supplies shape-local placement; converter coordinates have a downward Y axis. */
export declare function renderForeignVectorShape(shape: VisioShape, budget: ForeignVectorBudget): SVGGElement | undefined;
