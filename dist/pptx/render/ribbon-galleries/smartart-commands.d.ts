import type { RibbonGalleryModule } from './gallery-module.js';
import type { RibbonGalleryId } from './gallery-types.js';
/** Gallery-mode commands whose target follows the canvas selection in the contextual strip. */
export declare const SMARTART_NODE_COMMANDS: readonly [readonly ['promote', 'smartArtPromote'], readonly ['demote', 'smartArtDemote'], readonly ['moveUp', 'smartArtMoveUp'], readonly ['moveDown', 'smartArtMoveDown']];
/** Gallery ids that are SmartArt command buttons. */
export type SmartArtCommandGalleryId = Extract<RibbonGalleryId, 'smartArtAddShape' | 'smartArtAddShapeBefore' | 'smartArtAddShapeAbove' | 'smartArtAddBullet' | 'smartArtTextPane' | 'smartArtPromote' | 'smartArtDemote' | 'smartArtRightToLeft' | 'smartArtMoveUp' | 'smartArtMoveDown' | 'smartArtResetGraphic' | 'smartArtConvert'>;
/** The SmartArt command entries, keyed by gallery id, for the registry. */
export declare const SMARTART_COMMAND_MODULES: Record<SmartArtCommandGalleryId, RibbonGalleryModule>;
//# sourceMappingURL=smartart-commands.d.ts.map