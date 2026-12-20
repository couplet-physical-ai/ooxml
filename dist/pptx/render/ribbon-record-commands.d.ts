import type { RibbonGroupView } from './ribbon-command-view.js';
import { type RibbonGraphicTarget } from './ribbon-insert-state.js';
import { type SlideShowRibbonGroup } from './ribbon-slide-show-commands.js';
/** Shared presentation metadata; recording operations remain in the bindings. */
export declare const RECORD_COMMAND_GROUPS: readonly SlideShowRibbonGroup[];
/** The Record tab for `pptx-ui-ribbon-section`; the bindings keep the recording itself. */
export type RecordScope = 'current' | 'all';
export type RecordScopeCommand = 'record.camera.cameo' | 'record.manage.clear' | 'record.manage.reset';
export type RecordTarget = Pick<RibbonGraphicTarget, 'slides' | 'slideIndex' | 'canvasSize' | 'insert' | 'commitSlides'>;
export declare function recordScopeAvailable(id: RecordScopeCommand, target: RecordTarget, scope: RecordScope): boolean;
export declare function buildRecordRibbon(t: (key: string) => string, target?: RecordTarget): RibbonGroupView[];
//# sourceMappingURL=ribbon-record-commands.d.ts.map