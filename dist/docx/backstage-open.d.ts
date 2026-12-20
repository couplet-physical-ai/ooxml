import type { CloudFileProvider } from 'ooxml-core/embedding';
import type { PageContext } from './backstage-pages.js';
/** The places File > Open lists: this device first, then one per cloud provider. */
export declare function renderOpenPlaces({ handlers, t, content }: PageContext, providers: readonly CloudFileProvider[], device: () => HTMLElement[], heading: HTMLElement): void;
