/**
 * A large ribbon command's caption. Word breaks these only at spaces ("Get" / "Add-ins", never
 * "Get Add-" / "ins"), but a browser also breaks after a hyphen and no CSS property turns that
 * off, so each word sits in its own unbreakable span. Chinese and Japanese captions have no spaces
 * and Word wraps them between characters ("将墨迹转换为" / "数学公式"), so a word in those scripts
 * stays breakable text. `textContent` stays the caption, and the English caption is kept so a
 * locale change rewrites the words.
 */
export declare function writeLargeCaption(caption: HTMLElement, text: string, key?: string): void;
/** True for a word span written by {@link writeLargeCaption}, which localization leaves alone. */
export declare function isCaptionWord(element: Element): boolean;
