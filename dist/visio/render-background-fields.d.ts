import { type VisioDocument, type VisioPage } from 'ooxml-core/visio';
/**
 * The page's layers with each background page's page fields showing `page`, as Visio draws them:
 * PAGENAME() on a background reads the name of the foreground page that uses it.
 */
export declare function backgroundsUnder(model: VisioDocument, page: VisioPage, layers: VisioPage[]): VisioPage[];
