/**
 * `prefetchWebfonts` and `prepareWebfonts` for a product that draws without the Google Fonts
 * catalogue (Word, Excel, Visio): with downloads off they do what those do with a `null` base,
 * here and at once; with them on they load `webfont-request.ts`, and the catalogue with it, on
 * first use. Calls run in order, so an early stylesheet is always settled by the load it served.
 *
 * @module fonts/webfonts-lazy
 */
import type { PrefetchWebfontsOptions, PrepareWebfontsOptions } from './webfont-request.js';
import { type WebfontReadiness } from './webfonts-browser.js';
/**
 * `prefetchWebfonts` once the catalogue half has loaded. `currentBase` reads the product's setting
 * again then: a load turned off (or pointed elsewhere) meanwhile requests nothing.
 */
export declare function prefetchWebfontsLazily(options: PrefetchWebfontsOptions, currentBase: () => string | null): void;
/**
 * `prepareWebfonts`, loading the catalogue half first when downloads are on; like
 * {@link prefetchWebfontsLazily} it requests nothing when `currentBase` has changed by then.
 * Never rejects.
 */
export declare function prepareWebfontsLazily(options: PrepareWebfontsOptions, currentBase: () => string | null): Promise<WebfontReadiness>;
