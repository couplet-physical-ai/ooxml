import type { VbaProjectModel } from 'ooxml-core/vba';
import { type VbaHostObjects, type VbaUserFormBinding, type VbaRunModule, type VbaRunResult } from 'ooxml-core/vba/run';
export type RunFormAction = (modal: boolean, run: () => Promise<VbaRunResult | undefined>) => Promise<void>;
/** Bind only complete, supported designs. An unavailable form remains a
 * regular unbound form module, so unrelated macro entry points still work. */
export declare function projectForms(project: VbaProjectModel, modules: readonly VbaRunModule[], objects: VbaHostObjects, host: Node | null, locale: () => string, run?: RunFormAction): Map<string, VbaUserFormBinding>;
