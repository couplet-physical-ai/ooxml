import { type DiagramInsertPreset } from 'ooxml-core/diagram/ui';
import { type EditorLocale } from './localization.js';
export interface SmartArtDialog {
    readonly element: HTMLElement;
    readonly isOpen: boolean;
    /** Opens the dialog; `current` preselects a layout (Change Layout). */
    open(choose: (preset: DiagramInsertPreset) => void, current?: string): void;
    close(): void;
    setLocale(locale: EditorLocale): void;
}
/**
 * The dialog; `restoreFocus` runs when it closes. It fills `element`, a shell the editor placed
 * before the SmartArt UI loaded, or a new one.
 */
export declare function createSmartArtDialog(restoreFocus: () => void, element?: HTMLElement): SmartArtDialog;
