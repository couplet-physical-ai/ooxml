import type { VisioAction } from 'ooxml-core/visio';
import { type ViewerController } from './controller.js';
/** Visio orders a shape's actions by SortKey when any row has one, otherwise by row. */
export declare function orderedActions(actions: readonly VisioAction[]): VisioAction[];
/** Why an action cannot run now, or undefined when it can. */
export declare function actionBlock(action: VisioAction, editable: boolean): string | undefined;
/**
 * Adds the selected shape's Actions rows to its context menu, as Visio lists them below the
 * built-in commands: checked and disabled states are kept, and an action this editor cannot run
 * is shown disabled with the reason as its tip. Called each time the shape menu opens.
 */
export declare function syncShapeActions(menu: HTMLElement, target: 'shape' | 'page', controller: Pick<ViewerController, 'state' | 'applyEdits'>, announce: (message: string) => void): void;
