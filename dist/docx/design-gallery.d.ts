import { type ThemeCatalog } from 'ooxml-core/docx';
import type { EditorCore } from './editor-core.js';
import { type DesignMenu } from './design-ribbon-controls.js';
import { type Presets } from './design-gallery-entries.js';
export declare function applySavedDesignEffect(core: EditorCore, theme: ThemeCatalog): void;
export declare function openDocumentDesign(core: EditorCore, anchor: HTMLButtonElement, kind: DesignMenu, presets: Presets): void;
