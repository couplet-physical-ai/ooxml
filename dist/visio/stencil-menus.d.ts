import type { OfficeUiContextMenu } from '../menu/context-menu.js';
import { type Stencil } from './stencil-catalog.js';
import { type StencilFiles } from './stencil-files.js';
import type { ViewerController } from './controller.js';
export type StencilMenu = HTMLElement & Partial<Pick<OfficeUiContextMenu, 'openAt' | 'open' | 'close'>>;
export declare function bindStencilMenus(pane: HTMLElement, files: StencilFiles, masterMenu: StencilMenu, options: {
    quickIds: (stencil: Stencil) => readonly string[];
    changeQuick: (stencil: Stencil, id: string) => void;
    error: (message: string) => void;
    update: (id: string) => void;
    controller: () => ViewerController | undefined;
}): {
    menu: StencilMenu;
    openMasterMenu: (button: HTMLElement, x: number, y: number) => boolean;
    create: () => void;
    close: (id: string) => boolean;
    openSection(button: HTMLElement, id: string): void;
};
