import { type DocumentModel, type WordDesignDefaults, type WordDesignScheme } from 'ooxml-core/docx';
import type { EditorCore } from './editor-core.js';
/** Optional host-owned preferences for defaults and named custom schemes. */
export interface WordDesignPreferences {
    read(): unknown;
    write(value: WordDesignDefaults): void;
    schemes?: {
        read(): unknown;
        write(value: WordDesignScheme[]): void;
    };
}
export declare function wordDesignSeed(model: DocumentModel, preferences: WordDesignPreferences | undefined): {
    model: DocumentModel;
    effectName: "Banded Edge" | "Extreme Shadow" | "Frosted Glass" | "Glossy" | "Glow Edge" | "Inset" | "Milk Glass" | "Office" | "Office 2007-2010" | "Reflection" | "Riblet" | "Smokey Glass" | "Subtle Solids" | "Top Shadow" | undefined;
};
export declare const WORD_DESIGN_DEFAULT = "docx-design-default";
/** A saved effect can load after the editor mounts. Keep the fresh document's body and history. */
export declare function restoreWordDesignEffect(core: EditorCore, name: WordDesignDefaults['effectName']): void;
