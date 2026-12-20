import { type DiagramInsertPreset } from 'ooxml-core/diagram/ui';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
/** Opens the picker; resolves with the chosen preset, or undefined when cancelled. */
export declare function chooseSmartArt(ctx: EditorContext): Promise<DiagramInsertPreset | undefined>;
