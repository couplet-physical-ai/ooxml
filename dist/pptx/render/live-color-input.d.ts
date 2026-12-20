/**
 * PowerPoint's live colour inputs: the shared colour transaction controller, kept off the text of
 * an open list editor.
 *
 * @module render/live-color-input
 */
import type { LiveColorInput, LiveColorInputOptions } from '../../form/color-input/live-color-input.js';
export * from '../../form/color-input/live-color-input.js';
/**
 * The shared {@link createSharedInput}, without text shades for an element whose list editor is
 * open. A shade carries the runs of the model, and the editor takes a model change that does not
 * match its draft as a replacement and closes without the typed text. The settled pick goes through
 * the draft, as any other format does.
 */
export declare function createLiveColorInput<T, P extends object>(options: LiveColorInputOptions<T, P>): LiveColorInput;
//# sourceMappingURL=live-color-input.d.ts.map