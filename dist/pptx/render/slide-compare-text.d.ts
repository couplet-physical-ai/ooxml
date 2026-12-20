/**
 * The sentence a Compare panel shows for one {@link ElementChange}, spelled in the viewer's
 * language. `slide-compare` keeps the English sentence in `description`; every binding shows
 * `describeElementChange(change, t)` instead, so the wording is decided once.
 *
 * @module render/slide-compare-text
 */
import type { ElementChange } from './slide-compare.js';
type Translate = (key: string, params?: Record<string, string | number>) => string;
/** The change's description in the active language; the English sentence when no key resolves. */
export declare function describeElementChange(change: ElementChange, translate: Translate): string;
export {};
//# sourceMappingURL=slide-compare-text.d.ts.map