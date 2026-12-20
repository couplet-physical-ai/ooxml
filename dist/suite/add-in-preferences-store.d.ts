import type { OfficeAddInPreferences } from '../ribbon/add-in-preferences.js';
/**
 * A local manifest store shared by the suite and the demos. Its IndexedDB code
 * (`add-in-preferences-idb.ts`) downloads on the first read or write.
 */
export declare function createAddInPreferencesStore(name: string): OfficeAddInPreferences;
