import type { PptxAppProperties, PptxCoreProperties, PptxCustomProperty } from 'ooxml-core/pptx';
import { type BuildingBlockResult } from './building-block-actions.js';
/**
 * Framework-free document-properties workflow: the Summary fields, the custom properties and the
 * editable Statistics fields of the bundled Document Properties dialog, as a patchable snapshot.
 * The bundled dialog uses {@link documentPropertiesChanged} for its dirty check, so both agree on
 * what counts as a change.
 */
/** The core properties the dialog's Summary tab edits. */
export declare const EDITABLE_CORE_PROPERTY_KEYS: readonly ["title", "subject", "creator", "keywords", "description", "category"];
export type EditableCorePropertyKey = (typeof EDITABLE_CORE_PROPERTY_KEYS)[number];
/** The application properties the Statistics tab lets the user edit. */
export declare const EDITABLE_APP_PROPERTY_KEYS: readonly ['company', 'manager'];
export type EditableAppPropertyKey = (typeof EDITABLE_APP_PROPERTY_KEYS)[number];
/** The custom property types the Custom tab offers. */
export declare const CUSTOM_PROPERTY_TYPES: readonly ['lpwstr', 'i4', 'filetime', 'bool'];
export interface DocumentPropertiesSnapshot {
    core: PptxCoreProperties;
    custom: PptxCustomProperty[];
    /** The whole application part (statistics are read-only; only company and manager patch). */
    app: PptxAppProperties;
}
/** A partial change. Absent groups and fields stay as they are; an empty string clears a field. */
export interface DocumentPropertiesPatch {
    core?: Partial<Record<EditableCorePropertyKey, string>>;
    app?: Partial<Record<EditableAppPropertyKey, string>>;
    custom?: {
        /** Add, or replace by name. */
        set?: PptxCustomProperty[];
        /** Remove by name. */
        remove?: string[];
    };
}
/** What changed, shaped as the viewer's three property setters take it. */
export interface DocumentPropertiesUpdate {
    core?: Partial<PptxCoreProperties>;
    custom?: PptxCustomProperty[];
    app?: Partial<PptxAppProperties>;
}
/** Whether `draft` differs from `current` in a field the dialog edits. */
export declare function documentPropertiesChanged(current: {
    core: PptxCoreProperties;
    custom: readonly PptxCustomProperty[];
    app?: PptxAppProperties;
}, draft: {
    core: PptxCoreProperties;
    custom: readonly PptxCustomProperty[];
    app?: Partial<PptxAppProperties>;
}): boolean;
/** Whether the editable Statistics fields (company, manager) differ. */
export declare function appPropertiesChanged(current: PptxAppProperties | undefined, draft: Partial<PptxAppProperties> | undefined): boolean;
export type DocumentPropertiesPlan = ({
    ok: true;
    changed: boolean;
} & DocumentPropertiesUpdate) | {
    ok: false;
    code: 'invalid-data';
};
/**
 * Apply a patch to a snapshot without touching it: the updates to hand the viewer's setters, or
 * `invalid-data` when a field is not a string or a custom property is malformed (blank name, an
 * unknown type, a value that does not parse as its type).
 */
export declare function planDocumentPropertiesPatch(current: DocumentPropertiesSnapshot, patch: DocumentPropertiesPatch): DocumentPropertiesPlan;
export interface DocumentPropertiesActions {
    /** The current properties (copies; editing them changes nothing). */
    current: DocumentPropertiesSnapshot;
    /** Apply a patch. Validated; nothing is applied when any part is invalid. */
    apply: (patch: DocumentPropertiesPatch) => BuildingBlockResult;
}
export interface DocumentPropertiesActionsInput {
    current: () => DocumentPropertiesSnapshot;
    refuse: () => BuildingBlockResult | undefined;
    applyUpdate: (update: DocumentPropertiesUpdate) => void;
    complete: (result: BuildingBlockResult) => BuildingBlockResult;
}
export declare function buildDocumentPropertiesActions(input: DocumentPropertiesActionsInput): DocumentPropertiesActions;
//# sourceMappingURL=building-block-document-properties.d.ts.map