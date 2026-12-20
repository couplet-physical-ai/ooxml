/** Office's ScreenTip style: full tips, the name alone, or none. */
export type ScreenTipStyle = 'descriptions' | 'plain' | 'off';
export declare const isScreenTipStyle: (value: unknown) => value is ScreenTipStyle;
/** Put back every tip `applyScreenTips` set aside (before the ribbon is translated again). */
export declare function restoreScreenTips(root: ParentNode): void;
/**
 * Applies the ScreenTip style to a ribbon's `title` tooltips: "plain" drops the shortcut hint,
 * "off" removes the tip. The original is kept so the style can change back.
 */
export declare function applyScreenTips(root: ParentNode, style: ScreenTipStyle): void;
