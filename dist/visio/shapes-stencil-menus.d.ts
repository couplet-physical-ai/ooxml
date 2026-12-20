import { bindStencilMenus } from './stencil-menus.js';
export declare function wireStencilMenus(...args: Parameters<typeof bindStencilMenus>): {
    create: () => void;
    openSection: (button: HTMLElement, id: string) => void;
    close: (id: string) => boolean | undefined;
};
