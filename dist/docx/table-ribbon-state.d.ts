import type { EditorView } from 'prosemirror-view';
import type { EditorCore } from './editor-core.js';
import { tableTabContext } from './table-tab-context.js';
type Context = NonNullable<ReturnType<typeof tableTabContext>>;
export declare function syncTableControls(core: EditorCore, toolbar: HTMLElement, view: EditorView, context: Context | undefined, measure: boolean): void;
export {};
