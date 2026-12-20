/**
 * Bullet / Numbering Library picks as element patches, built on the ribbon's
 * own list machinery: `setElementBullets` turns the element's paragraphs into
 * a bulleted / numbered list exactly as the Bullets / Numbering buttons do
 * (markers, ordinals, paragraph metadata), and this module then gives each
 * marker the library's character + font or numbering scheme, keeping the
 * marker text in step with its `bulletInfo` so the renderer and writer agree.
 *
 * @module render/ribbon-galleries/list-library-apply
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { ElementBulletPatch } from '../bullet-toggle.js';
import type { BulletLibrarySpec } from './list-library-catalog.js';
/** Bullet the whole element with `spec`'s character and font (`null` = None). */
export declare function applyBulletLibrary(element: PptxElement, spec: BulletLibrarySpec | null): ElementBulletPatch;
/** Number the whole element with `scheme` (`null` = None). */
export declare function applyNumberingLibrary(element: PptxElement, scheme: string | null): ElementBulletPatch;
/** Whether every paragraph carries `spec`'s bullet (`null`: no paragraph has a list marker). */
export declare function hasBulletLibrary(element: PptxElement, spec: BulletLibrarySpec | null): boolean;
/** Whether every paragraph is numbered with `scheme` (`null`: no list markers). */
export declare function hasNumberingLibrary(element: PptxElement, scheme: string | null): boolean;
//# sourceMappingURL=list-library-apply.d.ts.map