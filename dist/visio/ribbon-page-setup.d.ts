import { type VisioBackgroundStyle, type VisioBorderStyle } from 'ooxml-core/visio';
import type { OfficeGalleryState, OfficeUiGallery } from '../ribbon/gallery.js';
/** Background colours offered by Design > Background Color. */
export declare const BACKGROUND_COLORS: readonly [readonly ["#FFFFFF", "White"], readonly ["#DEEBF7", "Light Blue"], readonly ["#E2F0D9", "Light Green"], readonly ["#FBE5D6", "Light Orange"], readonly ["#FFF2CC", "Light Gold"], readonly ["#EDEDED", "Light Gray"], readonly ["#44546A", "Dark Blue-Gray"]];
/** Design > Page Setup: Orientation, Size and Auto Size, with the Page Setup dialog launcher. */
export declare function pageSetupGroup(doc: Document): HTMLElement;
export declare function backgroundsState(reason: string | undefined, applied?: VisioBackgroundStyle | null): OfficeGalleryState;
export declare function bordersState(reason: string | undefined, applied?: VisioBorderStyle | null): OfficeGalleryState;
/** Enable a decoration gallery, or disable it with the reason as its tooltip. */
export declare function syncDecorationGallery(el: OfficeUiGallery, state: OfficeGalleryState, reason: string | undefined): void;
/** Design > Backgrounds: the Backgrounds and Borders & Titles galleries and Background Color. */
export declare function backgroundsGroup(doc: Document): HTMLElement;
