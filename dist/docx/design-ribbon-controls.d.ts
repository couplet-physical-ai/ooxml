import { loadThemePresets } from 'ooxml-core/drawingml';
import type { EditorCore } from './editor-core.js';
import type { RibbonIcon } from './ribbon-icons.js';
export type DesignMenu = 'theme' | 'colors' | 'fonts' | 'spacing' | 'effects' | 'default';
export declare function designControl(label: string, icon: RibbonIcon, menu: DesignMenu): HTMLButtonElement;
export declare function canEditDesign(core: EditorCore): boolean;
export declare function syncDesignControls(core: EditorCore, toolbar: HTMLElement): void;
export declare function loadDesignGallery(): Promise<[
    typeof import('./design-gallery.js'),
    Awaited<ReturnType<typeof loadThemePresets>>
]>;
export declare function preloadDesignGallery(): void;
export declare function openDesignMenu(core: EditorCore, menu: DesignMenu): Promise<void>;
