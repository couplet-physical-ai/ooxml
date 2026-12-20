import { target } from 'ooxml-core/xlsx/ui';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
type Target = NonNullable<ReturnType<typeof target>>;
/** Creates the Scenario Summary sheet; returns whether one was created. */
export declare function openScenarioSummary(ctx: EditorContext, t: Target): Promise<boolean>;
/** Copies the scenarios of another sheet onto this one; returns how many were added. */
export declare function openScenarioMerge(ctx: EditorContext, t: Target): Promise<number>;
export {};
