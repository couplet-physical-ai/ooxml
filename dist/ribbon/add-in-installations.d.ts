import type { LocalAddIn } from 'ooxml-core/automation/add-ins';
export declare const INSTALLED_ADD_IN_LIMIT = 32;
export declare function localAddIns(scope: Node): Map<string, LocalAddIn>;
