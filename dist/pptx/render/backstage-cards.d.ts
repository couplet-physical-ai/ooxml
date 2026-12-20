import type { BackstagePage } from './backstage.js';
/**
 * Every action card the File-tab backstage can show, keyed by the operation it
 * triggers rather than by its wording.
 *
 * The five bindings used to hardcode a title and a body string each, which made
 * the whole backstage untranslatable and let the copy drift: the same card
 * carried four different descriptions depending on which binding you opened it
 * in. Both halves now live here as a dictionary key plus an English fallback,
 * so a wording change lands everywhere at once and a translator only has to
 * translate it once.
 */
export type BackstageCardId = 'protect' | 'inspect' | 'embedFonts' | 'signatures' | 'versionHistory' | 'saveAsPptx' | 'saveAsPpsx' | 'saveAsPptm' | 'saveAsPpt' | 'pdf' | 'png' | 'video' | 'gif' | 'json' | 'copyImage' | 'print' | 'share';
export interface BackstageCard {
    id: BackstageCardId;
    /** English fallback, used when the host supplies no dictionary. */
    title: string;
    /** English fallback for the one-line description under the title. */
    body: string;
    titleKey: string;
    bodyKey: string;
}
export declare const BACKSTAGE_CARDS: Readonly<Record<BackstageCardId, BackstageCard>>;
/**
 * Which cards a backstage page shows, in order.
 *
 * `saveAsPptm` is listed on Save As but only rendered when the open deck
 * actually has macros, and on a read-only deck Info leaves out the cards that
 * change the file; the bindings pass what they know of the deck to
 * `customizeBackstageCards`, which decides both. A binding that renders its
 * result in order matches the others by construction.
 */
export declare const BACKSTAGE_PAGE_CARDS: Readonly<Partial<Record<BackstagePage, readonly BackstageCardId[]>>>;
/** The cards for a page, already resolved to their descriptors. */
export declare function backstageCardsFor(page: BackstagePage): readonly BackstageCard[];
//# sourceMappingURL=backstage-cards.d.ts.map