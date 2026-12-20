import { anchorsCurrent, markAnchorsCurrent, anchorsCurrentIn, paragraphAnchors, anchorsToModel, sameAnchorList, anchorMappingPlugin, RANGE_RULES, anchorStartNames, withWholeParagraphRanges, anchorsToEditor, sortAnchors, trackChangesPluginKey } from 'ooxml-core/docx/ui';
import { PluginKey } from 'prosemirror-state';

// src/docx/bookmark-anchors.ts
var BOOKMARK_ANCHORS = "bookmarkAnchors", bookmarkAnchorsKey = new PluginKey("docx-bookmark-anchors");
function editorBookmarkAnchors(paragraph, content) {
  let size = Array.isArray(content) ? content.reduce((sum, node) => sum + node.nodeSize, 0) : content.size, anchors = withWholeParagraphRanges(
    anchorsToEditor(content, paragraph.bookmarkAnchors?.anchors ?? []),
    paragraph.bookmarks ?? [],
    size
  );
  return anchors.length ? sortAnchors(anchors) : null;
}
function paragraphNodeWithBookmarks(paragraph, children, create) {
  let node = create(editorBookmarkAnchors(paragraph, children)), anchors = paragraph.bookmarkAnchors, starts = new Set(
    (anchors?.anchors ?? []).filter((anchor) => anchor.edge === "start").map((a) => a.name)
  );
  return (!anchors || anchorsCurrent(paragraph.runs, anchors)) && (paragraph.bookmarks ?? []).every((name) => starts.has(name)) && markAnchorsCurrent(node, BOOKMARK_ANCHORS), node;
}
function modelBookmarkAnchors(node, runs, previous) {
  if (!anchorsCurrentIn(node, BOOKMARK_ANCHORS)) return previous?.bookmarkAnchors;
  let anchors = node.attrs[BOOKMARK_ANCHORS];
  return anchors?.length ? paragraphAnchors(runs, anchorsToModel(node.content, anchors)) : void 0;
}
function sameBookmarkAnchors(previous, node, runs) {
  return anchorsCurrentIn(node, BOOKMARK_ANCHORS) ? sameAnchorList(
    modelBookmarkAnchors(node, runs, previous)?.anchors,
    previous.bookmarkAnchors?.anchors
  ) : true;
}
function netStepMaps(trs) {
  let tracked = -1;
  if (trs.forEach((tr, index) => {
    tr.getMeta(trackChangesPluginKey)?.tracked && (tracked = index);
  }), tracked < 0) return trs.flatMap((tr) => tr.mapping.maps);
  let undone = trs.slice(0, tracked).reduce((sum, tr) => sum + (tr.docChanged ? tr.steps.length : 0), 0);
  return [
    ...trs[tracked].mapping.maps.slice(undone),
    ...trs.slice(tracked + 1).flatMap((tr) => tr.mapping.maps)
  ];
}
function bookmarkAnchorsPlugin() {
  return anchorMappingPlugin({
    key: bookmarkAnchorsKey,
    attr: BOOKMARK_ANCHORS,
    cleared: { [BOOKMARK_ANCHORS]: null, bookmarks: [] },
    derive: (anchors) => ({ bookmarks: anchorStartNames(anchors) }),
    rules: RANGE_RULES.bookmark,
    stepMaps: netStepMaps
  });
}

export { BOOKMARK_ANCHORS, bookmarkAnchorsPlugin, modelBookmarkAnchors, paragraphNodeWithBookmarks, sameBookmarkAnchors };
