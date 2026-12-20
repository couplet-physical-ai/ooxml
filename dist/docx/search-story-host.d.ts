import type { EditorCore } from './editor-core.js';
import type { SearchStoryHost } from './search-story-replace.js';
/**
 * The editor's stories for Find. Headers, footers and notes open on the continuous surface (the
 * Draft view), so a match in one switches Print Layout to it, as the Navigation pane's headings do.
 * A comment match opens the Comments pane on its thread.
 */
export declare function editorSearchStories(core: EditorCore): SearchStoryHost;
/**
 * A story editor Find opened keeps its selection while the focus stays in Find. When the focus
 * leaves Find for anywhere but that editor or the ribbon, the editor closes, as it does when it
 * loses the focus itself.
 */
export declare function closeStoryWhenFindBlurs(core: EditorCore, panel: HTMLElement): void;
