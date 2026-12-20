import { quickAccessCategory } from './chunk-HE4YSTVP.js';
import { editorPdfContext } from './chunk-CY25UOY3.js';
import { currentModel } from './chunk-463Q2PDG.js';
import { applyCharacterStyle, syncCharacterStylePicker, tableCellSelectionPlugin, patchTableNode, splitWithFollowingStyle, localizedStyleName, characterStyleAtSelection, createStyleDialog, commitStyleEdit, selectionStyle } from './chunk-NZ76TWNO.js';
import { createPrintLayoutController, writeRecipientDelimiter, DEFAULT_RECIPIENT_DELIMITER, RECIPIENT_DELIMITERS, readRecipientDelimiter } from './chunk-5HU3PQQO.js';
import { REMOTE_TRANSACTION_META, syncForcedTrackingControls, withForcedTracking, saveEditorModel, trackChangesPlugin, forcedTrackingPlugin, enforceTracking } from './chunk-P6JCKCV7.js';
import { attachRibbonHistoryKeys } from './chunk-4Y4U2AOD.js';
import { formatSummary, findDocumentMatches, replaceTargets } from './chunk-SFVDSG4U.js';
import { pictureTransformCss, headerFooterElement, pageNumbers, addRevisionClasses } from './chunk-H26HB43J.js';
import { outdentListItem, indentListItem, exitListOnEmptyEnter, wordPicturesPlugin, stageWordPictures, pastePayload, pictureClipboardPlugin, selectedTextBox, updateTextBox, insertTextBox, applyPictureBulletList, pasteClipboard, copyOrCut, runListAction, attachPictureDrop, listKindOf, refreshFieldResults, PasteController, pasteOptionsPlugin, selectionIsListKind, setShading, setBorders, setDropCap, clipboardReadAllowed, dismissPasteOptions, pastedRange, textBoxDrawingAttrs, applyPasteOption } from './chunk-AQKPCMVE.js';
import { tableBorderContext, setCellBorders } from './chunk-BO7GNTYD.js';
import { toggleFormat, applyParagraphFormat, applyPageStyles, syncFontControls, applyFontFormat, readParagraphFormat, characterBorderState, selectionScript, toggleVerticalAlign, toggleCharacterBorder, applyHighlight, applyFontColor, applyFont, applyUnderlineColor, clearFormatting, insertTable, updateParagraphs, effectiveFont, bookmarkRanges, resolvedAttrs, MAX_TABLE_ROWS, MAX_TABLE_COLUMNS } from './chunk-XWL74VPF.js';
import { canExecuteTableCommand, executeTableCommand, tableCommandUnavailableReason } from './chunk-GQ6ZFMWB.js';
import { assignMissingParagraphIds, withStyleCatalogs, docToModel, modelToDoc } from './chunk-K4FGM2B5.js';
import { bookmarkAnchorsPlugin, BOOKMARK_ANCHORS } from './chunk-FYS4BTHB.js';
import { newPicturePartName, PICTURE_TYPES, readBytes, stagePicture, insertPictures, pictureSize, insertPicture } from './chunk-MXVJ7MH6.js';
import { withSlot, nextPartName, newHeaderFooterId, enableSlot, withWatermark, currentWatermark, withPageNumber, withBlankHeaderFooter } from './chunk-JHMMITZQ.js';
import { currentSectionIndex, sectionsOf, withSection, insertSectionBreak, sectionBreaksPlugin, setTitlePage, setLineNumbering, setVerticalAlign, setPageNumbering, setColumns, setOrientation, setMargins } from './chunk-PHLBU5RE.js';
import { pageAnchorPlugin, inkNodeView, placePicture, renderStoryPreview, paintPicture, paintShape } from './chunk-CFP6QF4N.js';
import { runStylesPlugin, createDecorationSet, scaleMeasurer, DecorationCache, textblockEdit, tableStyleAt, AttributeCache, displayParagraph, visitStyledParagraphs, withChildLookup, blockRangeEdit, incrementalBlockLimit, removeDecorations, ORIGINAL_PARAGRAPH_RESET, themeFontOf, decorationsWithin } from './chunk-JNQGRNCT.js';
import { createCanvasMeasurer } from './chunk-SJPO6FLV.js';
import { appendInlineNode as appendInlineNode$1 } from './chunk-FU4VYB3J.js';
import { openSignDialog, signedLineOverlay } from './chunk-7MUUI6G5.js';
import { SmartArtSlot, smartArtNodeView } from './chunk-22NL5G6F.js';
import { focusView } from './chunk-PZBPXGA7.js';
import { setRibbonLocale, DEFAULT_REVIEW_MARKUP, toggleReviewMarkup, reviewersOf, syncShowMarkupMenu, syncTableTab, syncSmartArtDesign, syncHeaderFooterRibbon, createRibbon, INSERT_LINK_BINDING, insertPlainText, syncMultilingualControls, syncShapeFormat, syncPictureFormat, syncArrange, syncChartDesign, shownChanges, createShortcutRegistry, installKeyboard, syncSelectTitles, TABLE_TABS, applyMultilingualAction, formatDateTime, isMacPlatform, balloonElement, INSERT_COLUMN_BREAK_BINDING, insertLinkShortcutKeys, paragraphBalloons, tableBalloon, cellBalloon, EDITOR_BINDING_LABELS, formatKeys, FIELD_BINDING_LABELS } from './chunk-MEMDL3FU.js';
import { syncMailingsRibbon } from './chunk-JSYSA4ZH.js';
import { secondaryDrawingDecorations, selectOnDrawingMouseDown, extendsDrawingSelection, isArrangeDrawing, drawingPositions, selectDrawing } from './chunk-3LT6TJYK.js';
import { DOCX_EDITOR_ATTRIBUTES, isDocxEditorAttribute, applyAttribute, DEFAULT_REVIEW_AUTHOR, reflectAttribute, DEFAULT_FILE_NAME, normalizeReviewDisplay } from './chunk-ZZUX2FBI.js';
import { applyRibbonVisibility, reapplyRibbonVisibility, EMPTY_RIBBON_LAYOUT, readRibbonLayout, arrangeRibbon, writeRibbonLayout } from './chunk-WOFLDOT6.js';
import { syncReferencesRibbon, referencesReason } from './chunk-SQRRQOZ2.js';
import { selectedPicturePos, cropPictureToAspectAt, formatPictureAt, setPictureWrap, pictureOf, setGraphicsFillAt, isPictureNode, selectPictureAt, VML_CROP_REASON, VML_EDIT_REASON, setPictureCropAt, pictureWrapOf, setPictureShapeAt } from './chunk-2AZB2GWX.js';
import { equationTrackPlugin, selectedEquationPos } from './chunk-ANRZNAGD.js';
import { setShapeFill, setShapeOutline, setShapeWeight, setShapeSize, setShapeWrap, insertDrawnShape, setShapeText } from './chunk-CBKCDKX5.js';
import { groupMemberPlugin, tablePropertiesContext, selectGroupMember, editSelectedMember } from './chunk-IGOO5A6Z.js';
import { setFontFamilyItems } from './chunk-LACM3QU7.js';
import { nextFloatHeight, locateFloat, selectedFloat, isShapeFloat, boxOf, place, shapeSpecOf, isFloat, parsePlacement, number, CURSORS } from './chunk-SSC5GBMW.js';
import { isDocumentView, DOCUMENT_VIEWS } from './chunk-XKXWONYI.js';
import { parseDiagram } from './chunk-RGEZWTHL.js';
import { schema, paragraphStyle } from './chunk-QGWYIPRI.js';
import { closeRibbonOverflow, refitRibbon } from './chunk-6IHET2RT.js';
import { yjsPresenceProfile } from './chunk-Z4SR72A7.js';
import { wordDesignSeed, restoreWordDesignEffect, WORD_DESIGN_DEFAULT } from './chunk-LWXPNR6X.js';
import { isPdfBytes, wordOutputExtension, wordBlob, savedWordFileName, downloadBytes, wordCopyName, docxFileName, withExtension, announceFileCommand, downloadText } from './chunk-73XQRWYU.js';
import { protectWordCopy } from './chunk-LLGB4QNL.js';
import { createDialogShell, dialogActions, onDialogDismiss, isDialogOpen, localizeDialog, setDialogOpen } from './chunk-3KBFP3ZH.js';
import { syncDesignControls, openDesignMenu } from './chunk-QXQX7BJN.js';
import { numberInput, labelled, fieldset, row, checkbox, selectOf, dialogButton, textInput } from './chunk-YWXTCBDD.js';
import { panelOf, setTabHidden, tabButtons } from './chunk-PRM37JPW.js';
import { launcher, row as row$1 } from './chunk-MYBHPSZO.js';
import { closeRibbonPopover, mountPopover, openListPopover } from './chunk-YT74G3VA.js';
import { ribbonIcon } from './chunk-AIVGOBMC.js';
import { emit, on } from './chunk-KGFONXPF.js';
import { normalizeEditorLocale, findLocalizedControl, formatPageStatus, translate, translateUiText, formatWordCount, localizeElement, localeOf, translateTemplate } from './chunk-Z7YCQDRB.js';
import { hasEditorStrings, loadEditorStrings } from './chunk-H5AT22L4.js';
import { proofingCategory, addInOptionsCategory, macroSettingsSection } from './chunk-UQKR6PXW.js';
import { createHostFonts } from './chunk-XI5HL4OA.js';
import { FileRecovery, statusLayout, watchStatusWidth, compactPageText } from './chunk-J4XFAMUY.js';
import { createQuickAccessPreferences, createQuickAccessToolbar, QUICK_ACCESS_DEFAULTS } from './chunk-QXUZVJLI.js';
import { captureScreenshotFile } from './chunk-WFDL47XY.js';
import { releaseDetachedStyles, prepareWebfontsLazily, prefetchWebfontsLazily, hasOwnClipboard, createSignatureChrome, attachShareDialog, connectedServicesLabels, signaturePanel } from './chunk-HJEASPVI.js';
import { effectiveFontDownloads, FONT_DOWNLOADS_DEFAULT, fontDownloadLock, DEFAULT_RECOVERY_OPTIONS, recoveryCategory } from './chunk-ZTMS5MDP.js';
import { pickOfficeIcon } from './chunk-4W2AFXBW.js';
import { syncGoogleWebfontStylesheet, webfontRunsKey, prefetchLinkId } from './chunk-47WTSTKU.js';
import { ProductVba } from './chunk-B7NSABTB.js';
import { applyHostRibbonTabs, createHostBackstagePages, inHostHiddenTab } from './chunk-IKIYZBGE.js';
import { withHostMenuItems } from './chunk-4XU3UNPE.js';
import { syncInstalledRibbonTabs, syncRibbonAddIns } from './chunk-NUGU4KG5.js';
import { watchOfficeAddIns, openOfficeAddIns } from './chunk-5TRTA4XT.js';
import { pickOfficeSymbol, defineRuler, saveProgressLabel, defineSearchField, defineTitleBar, defineRibbonActions, defineBackstage, defineStatusBar, defineZoomSlider, defineContextMenu, defineOptionsDialog, optionsLabels, defineConnectedServices, userInterfaceSection, personalizeSection, optionText, unavailableCategory, defineOpenPlaces } from './chunk-H3QEETLK.js';
import { defineCommentsPane } from './chunk-TZ2VVY2T.js';
import { showInTopLayer, placePopover, hideFromTopLayer } from './chunk-QHBIZZ3I.js';
import { hostFontsSettled, onFontSetChange } from './chunk-XGNGEFUC.js';
import { legacyThemeAliases, legacyThemeBridge, installOfficeUiThemeFor } from './chunk-EI3LIISV.js';
import { defineSwitch } from './chunk-CTSB7KYE.js';
import { alertDialog, confirmDialog } from './chunk-UBTDBINW.js';
import { composedWithin } from './chunk-5M7LW5LN.js';
import { registerIcon } from './chunk-BLDJNF5J.js';
import { definer } from './chunk-RC3W3CDI.js';
import { createDocument, onDocxChartPainter, onDocxDiagramPreview, inspectDocument, pageSizeOf, columnPreset, applyPageSetup, sectionLayoutJson, parseSharedBuildingBlocks, glossaryEntryKey, sharedBuildingBlocksValue, resolveTablePropertyRevisions, resolveCellMark, tocEntries, pictureCropOf, uncroppedPictureSize, SHAPE_PALETTE, tableOfFiguresInstruction, findTableOfContents, fieldName, loadFormulaTableReferences, enforceProtection, verifyProtectionPassword, removeDocumentInformation, styleLocks, overridesTableStyleFontSizeAndJustification, planNoteConversion, retargetNoteReference, ST_NumberFormat, unequalColumnPreset, setPageSize, embeddedFontFiles, allowedParagraphStyles, latentStyleChoices, listedStyles, lineSpacingLabel, formatNoteNumber, autoCorrectTextInput, ensureListDefinition, twips, hasFormatCriteria, hasReplaceFormat, plainText, isValidPictureCrop, setPictureCrop, shapeSvg, newShape, tocHyperlinks, DEFAULT_TOC_INSTRUCTION, tocBookmarks, buildTableOfContents, tocCaptionLabel, loadDocxChartPainter, WordPasteStyles, styleCatalogsOf, resolveParagraphFormatting, contextualStyleId, prepareListNumberFormats, styleDisplayName, isGalleryStyle, stylesForApply, lineSpacingValue, canEditControlContent, controlDate, formDropDownIndex, transformCase, twipsFromPixels, isDirectionalPreset, normalizeWordClipboardHtml, createListDefinition, isRunHiddenForReview, isParagraphMarkMergedForReview, computeListLabels, contextualSpacingTwips, displayListLabel, hasEditableMembers, groupMemberAt, groupMemberBox, numberNotesInOrder, headingLevel, WORD, resolveParagraphNumbering, resolveRunFormatting, listNumberDecoration, resolveThemeColorReference, pictureBulletSizePt, groupMemberTransform, allowedCharacterStyles, wordHighlightColors, documentStats } from 'ooxml-core/docx';
import { loadDocument, isOoxmlCryptoError } from 'ooxml-core/docx/load';
import { expectDefined, WORD_CAPABILITY_ACTIONS, normalizeThemeMode, applyThemeColors, DirtyState, locksStories, forcesTrackChanges, isWordYjsRemoteTransaction, repairCollaborativeDocumentIds, HEADER_FOOTER_INPUT, CONTROL_EDIT_META, trackChangesPluginKey, normalizeRibbonActions, wordYjsPluginKey, wordYjsRedo, wordYjsUndo, createCollaborationIdGenerator, insertContentControl, sectionPartsJson, fitZoomPercent, selectionRange, changeAtCursor, hasAnyChange, hasCommentAnchors, commentIdsAtSelection, documentWordCount, commentLifecyclePlugin, fieldGuardPlugin, fieldSelectPlugin, tableStructureGuardPlugin, contentControlPlugin, formFieldGuardPlugin, symbolFontPlugin, positionalTabInputPlugin, setTableRevisionResolver, setCellMarkResolver, loadWordReferences, loadWordTableTools, commentAnchors, removeCommentThread, removeCommentAnchor, deleteComment, updateCommentThreads, addComment, commentThreadsFromDoc, toggleTrackChanges, goToNextChange, goToPreviousChange, acceptRevisionRange, rejectRevisionRange, acceptAllChanges, rejectAllChanges, goToComment, revealRange, fieldsInRange, editorFields, fieldLinkAt, isNavigableHref, setEditableRegion, editRestrictionPlugin, notePartsJson, restoreNoteParts, inlineNodeRun, runToInlineNodes, NotePartsStep, restrictedControls, DERIVED_TRANSACTION_META, controlAtSelection, changesContentControlTags, editRestrictionOf, editableRanges, formattingLimited, insertWordHardBreak, sameJson, markGenerated, FIND_SCOPES, FindPatternError, refusesFormatting, otherChangeAuthorsInRow, unlinkFields, removeWordLink, setFieldsLocked, wordLinkRangeAt, nextEditableRegion, editRestrictionKey, chartNodeSpec, SectionPartsStep, toggleCheckboxControl, chooseListItem, everyControlSpan, controlOccurrences, controlOfMark, formFieldBeside, formFieldOfNode, formFieldLocked, toggleFormCheckboxAt, selectFormDropDownAt, countCharactersWithoutSpaces, countWords, findStories, findStoryKey, findStoryGroup, findStoryScope, replacementParts, backstageFocus, setFieldInstruction, hyperlinkInstruction, applyWordLink, appendInlineNode, paragraphFromAttrs, paragraphFormattingRevision, rowRevisionOf, paragraphMarkRevision, formattingRevision, paragraphBoxGroups, withParagraphThemeColors, applyRunFormattingPatch, editCommentText, setCommentThreads, selectedChart, paragraphMarkRun, chooseDate, WORD_CAPABILITY_MENU_ITEMS, WORD_CAPABILITY_SHORTCUTS, WORD_CAPABILITY_BACKSTAGE_PAGES, WORD_CAPABILITY_FILE_COMMANDS, resolveComment, replyToComment, editableControlRanges, fieldShadingRanges, decorationRanges } from 'ooxml-core/docx/ui';
import { history, redo, undo, closeHistory } from 'prosemirror-history';
import { Schema, DOMSerializer, Slice, Mark, Fragment, DOMParser as DOMParser$1 } from 'prosemirror-model';
import { PluginKey, TextSelection, EditorState, Plugin, NodeSelection, Selection } from 'prosemirror-state';
import { EditorView, DecorationSet, Decoration } from 'prosemirror-view';
import { optionStrings, translateCollabText } from 'ooxml-core/i18n';
import { isUpdateRefusal, UpdateRefusedError, collaborationStateOf, sanitizeUserName, onCollaborationStateChange } from 'ooxml-core/collab/light';
import { keymap } from 'prosemirror-keymap';
import { chainCommands, baseKeymap, selectAll, splitBlock } from 'prosemirror-commands';
import { ReplaceStep, ReplaceAroundStep, AttrStep } from 'prosemirror-transform';
import { fieldCodeKey, collectDocxWebfontRuns, layoutDocumentModel, fieldPageLookup, contentControlTagMetrics, cssFontStack, legacyTextStartPx, contentControlTagTitleOffset, contentControlTagStyle, placeTab, tagEdgeArc, contentControlTagMarker, tagPathData } from 'ooxml-core/docx/layout';
import { GLB_PART_CONTENT_TYPE, imageContentType } from 'ooxml-core/drawingml';
import { pictureUrl, normalizeMimeType } from 'ooxml-core/opc';
import { hiddenRibbonTabs, FILE_RIBBON_TAB, isCapabilityEnabled, capabilityHiddenActions, hasUntrustedVbaProject, mergeHiddenActions, saveToStorageResult, documentSaveMeta, documentSaveReason, withoutHiddenEntries } from 'ooxml-core/embedding';
import { crc32 } from 'ooxml-core/digest';
import { resolveGoogleFontsCss2Base } from 'ooxml-core/text';

// src/docx/collaboration-loader.ts
var loaded, loading;
function provideDocxCollaborationStack(stack) {
  loaded ??= stack;
}
function docxCollaborationReady() {
  return loaded !== void 0;
}
function docxCollaborationStack() {
  if (!loaded)
    throw new Error(
      "Word collaboration is not loaded: await prepareDocxCollaboration() before starting it."
    );
  return loaded;
}
async function prepareDocxCollaboration() {
  loaded || (loading ??= import('./collaboration-stack-UA5PFV3D.js').then(
    ({ docxCollaborationStack: stack }) => loaded ??= stack,
    (cause) => {
      throw loading = void 0, cause;
    }
  ), await loading);
}

// src/docx/shell-labels.ts
function setLabel(element, value) {
  element && element.getAttribute("aria-label") !== value && element.setAttribute("aria-label", value);
}
function applyShellLabels(host, paper, locale) {
  setLabel(host, translate(locale, "Document editor")), setLabel(paper, translate(locale, "Document page"));
}
function documentCounts(view, language) {
  let { from, to, empty } = view.state.selection, text = empty ? view.state.doc.textBetween(0, view.state.doc.content.size, `
`, " ") : view.state.doc.textBetween(from, to, `
`, " "), paragraphs = 0;
  return view.state.doc.nodesBetween(
    empty ? 0 : from,
    empty ? view.state.doc.content.size : to,
    (node) => {
      node.type.name === "paragraph" && node.textContent.trim() && paragraphs++;
    }
  ), {
    words: countWords(text, language),
    charactersWithSpaces: [...text.replace(/\n/g, "")].length,
    charactersWithoutSpaces: countCharactersWithoutSpaces(text),
    paragraphs
  };
}
var close, open;
function closeWordCount(scope) {
  (!scope || composedWithin(open, scope)) && close?.();
}
function showWordCount(anchor, view, locale = localeOf(anchor), language, root = anchor.getRootNode()) {
  close?.();
  let counts = documentCounts(view, language), document2 = anchor.ownerDocument, panel = document2.createElement("div");
  panel.tabIndex = -1, panel.className = "ribbon-popover dve-word-count", panel.setAttribute("role", "dialog"), panel.setAttribute("aria-label", translate(locale, "Word count"));
  let number2 = new Intl.NumberFormat(locale), rows = [
    ["Words", counts.words],
    ["Characters (no spaces)", counts.charactersWithoutSpaces],
    ["Characters (with spaces)", counts.charactersWithSpaces],
    ["Paragraphs", counts.paragraphs]
  ];
  for (let [label, value] of rows) {
    let name = document2.createElement("span");
    name.textContent = translate(locale, label);
    let amount = document2.createElement("strong");
    amount.textContent = number2.format(value), panel.append(name, amount);
  }
  let dismiss = document2.createElement("button");
  dismiss.type = "button", dismiss.className = "dve-word-count-close", dismiss.textContent = translate(locale, "Close");
  let closeAndRestore = () => {
    close?.(), anchor.isConnected && anchor.focus({ preventScroll: true });
  };
  dismiss.addEventListener("click", closeAndRestore), panel.append(dismiss), (root instanceof ShadowRoot ? root : document2.body).append(panel), showInTopLayer(panel), placePopover(panel, anchor.getBoundingClientRect());
  let outside = (event) => {
    event.composedPath().includes(panel) || close?.();
  }, escape = (event) => {
    event.key === "Escape" && (event.preventDefault(), closeAndRestore());
  };
  document2.addEventListener("pointerdown", outside, true), document2.addEventListener("keydown", escape, true), open = panel, close = () => {
    document2.removeEventListener("pointerdown", outside, true), document2.removeEventListener("keydown", escape, true), hideFromTopLayer(panel), panel.remove(), close = open = void 0;
  }, panel.focus({ preventScroll: true });
}
var blank;
function releaseStateCaches() {
  if (!blank) {
    let schema2 = new Schema({ nodes: { doc: { content: "text*" }, text: {} } }), state = EditorState.create({ schema: schema2, plugins: [history()] });
    blank = { state, view: new EditorView(null, { state, editable: () => false }) };
  }
  blank.state.apply(blank.state.tr.insertText(" ")), blank.view.endOfTextblock("forward");
}

// src/docx/add-in-selection-loader.ts
async function loadWordAddInSelection(current2) {
  let { wordAddInSelection } = await import('./add-in-selection-ZP3SRH4U.js');
  return wordAddInSelection(current2);
}

// src/docx/add-in-mount.ts
function watchWordAddIns(root, core) {
  return watchOfficeAddIns(
    root,
    (label) => translate(core.locale, label),
    "word",
    () => core.locale,
    () => loadWordAddInSelection(() => core.targetView()),
    syncInstalledRibbonTabs
  );
}
function findTable(blocks, id) {
  for (let block of blocks)
    if (block.type === "table") {
      if (block.id === id) return block;
      for (let row3 of block.rows)
        for (let cell of row3) {
          let nested = findTable(cell.sourceBlocks ?? [], id);
          if (nested) return nested;
        }
    }
}
function replaceTable(blocks, id, table) {
  return blocks.map((block) => block.type !== "table" ? block : block.id === id ? table : block.rows.some((row3) => row3.some((cell) => cell.sourceBlocks?.length)) ? {
    ...block,
    rows: block.rows.map(
      (row3) => row3.map(
        (cell) => cell.sourceBlocks ? { ...cell, sourceBlocks: replaceTable(cell.sourceBlocks, id, table) } : cell
      )
    )
  } : block);
}
function registerTableRevisionResolver(view, getModel, setModel) {
  setTableRevisionResolver(view, (tr, pos, node, mode, revision) => {
    let model = getModel(), id = String(node.attrs.id ?? ""), table = findTable(model.blocks, id);
    if (!table) return;
    let resolved = structuredClone(table);
    resolveTablePropertyRevisions(resolved, mode), setModel({ ...model, blocks: replaceTable(model.blocks, id, resolved) }), mode === "reject" && !revision.prior && patchTableNode(tr, pos, node, resolved, model.tableStyles, model.theme);
  });
}
function registerCellMarkResolver(view, getModel, setModel) {
  setCellMarkResolver(view, (tr, pos, node, id, mode) => {
    let model = docToModel(tr.doc, getModel()), tableId = String(node.attrs.id ?? ""), table = findTable(model.blocks, tableId);
    if (!table) return;
    let resolved = structuredClone(table), rowIndex = resolved.rows.findIndex(
      (row3) => row3.some((cell) => cell.cellRevision?.id === id)
    );
    if (rowIndex < 0) return;
    let column = resolved.rows[rowIndex].findIndex((cell) => cell.cellRevision?.id === id);
    resolveCellMark(resolved, rowIndex, column, mode);
    let blocks = replaceTable(model.blocks, tableId, resolved);
    if (setModel({ ...model, blocks }), !resolved.rows.length) {
      tr.delete(pos, pos + node.nodeSize);
      return;
    }
    let drawn = modelToDoc({ ...model, blocks: [resolved] }).firstChild;
    drawn && tr.replaceWith(pos, pos + node.nodeSize, drawn);
  });
}
function cellDepth($pos) {
  for (let depth = $pos.depth; depth > 0; depth--)
    if ($pos.node(depth).type.name === "tableCell") return depth;
  return -1;
}
function outerTableDepth($pos) {
  for (let depth = 1; depth <= $pos.depth; depth++)
    if ($pos.node(depth).type.name === "table") return depth;
  return -1;
}
function cellPositions(table, start2) {
  let positions = [], rowPos = start2;
  return table.forEach((row3) => {
    let cellPos = rowPos + 1;
    row3.forEach((cell) => {
      positions.push(cellPos);
      let childPos = cellPos + 1;
      cell.forEach((child) => {
        child.type.name === "table" && positions.push(...cellPositions(child, childPos + 1)), childPos += child.nodeSize;
      }), cellPos += cell.nodeSize;
    }), rowPos += row3.nodeSize;
  }), positions;
}
function positionsAround($pos) {
  let depth = outerTableDepth($pos);
  return depth < 0 ? [] : cellPositions($pos.node(depth), $pos.start(depth));
}
function selectCell(state, pos) {
  let cell = state.doc.nodeAt(pos), from = TextSelection.near(state.doc.resolve(pos + 1), 1), end3 = pos + cell.nodeSize - 1, childPos = pos + 1;
  cell.forEach((child) => {
    child.type.name === "table" && (end3 = Math.min(end3, childPos)), childPos += child.nodeSize;
  });
  let to = TextSelection.near(state.doc.resolve(end3), -1);
  return TextSelection.create(state.doc, from.from, Math.max(from.from, to.to));
}
function cellTab(direction) {
  return (state, dispatch, view) => {
    if (view && !view.editable) return false;
    let { $from } = state.selection, depth = cellDepth($from);
    if (depth < 0) return false;
    let positions = positionsAround($from), index = positions.indexOf($from.before(depth)), target = positions[index + direction];
    if (target !== void 0)
      return dispatch && dispatch(state.tr.setSelection(selectCell(state, target)).scrollIntoView()), true;
    if (direction === 1 && view && canExecuteTableCommand(view, "rowAfter") && dispatch) {
      executeTableCommand(view, "rowAfter");
      let rebuilt = view.state, $caret = rebuilt.selection.$from, rebuiltDepth = cellDepth($caret);
      if (rebuiltDepth >= 2) {
        let table = $caret.node(rebuiltDepth - 2), last = table.lastChild, first = last?.firstChild ? $caret.before(rebuiltDepth - 2) + 1 + table.content.size - last.nodeSize + 1 : void 0;
        first !== void 0 && view.dispatch(rebuilt.tr.setSelection(selectCell(rebuilt, first)).scrollIntoView());
      }
      return true;
    }
    return true;
  };
}

// src/docx/page-break-command.ts
function insertBreakCommand(kind) {
  return (state, dispatch, view) => {
    if (view && !view.editable) return false;
    if (!dispatch) return true;
    let transaction = state.tr.replaceSelectionWith(schema.nodes.pageBreak.create({ kind }), false).scrollIntoView();
    return dispatch(transaction), true;
  };
}
var insertPageBreak = insertBreakCommand("page"), insertColumnBreak = insertBreakCommand("column");
var SIZES = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72], DEFAULT_SIZE = 11;
function steppedFontSize(size, direction) {
  return direction === "grow" ? SIZES.find((step) => step > size) ?? Math.min(size + 2, 1638) : SIZES.filter((step) => step < size).pop() ?? Math.max(size - 2, 1);
}
function stepFontSize(view, direction) {
  let { state } = view, marks3 = state.selection.empty ? state.storedMarks ?? state.selection.$from.marks() : state.doc.nodeAt(state.selection.from)?.marks ?? state.selection.$from.marks(), size = Number(marks3.find((mark2) => mark2.type === schema.marks.font)?.attrs.size);
  applyFont(view, "size", String(steppedFontSize(size || DEFAULT_SIZE, direction)));
}
function adjustFontSizeOnePoint(view, delta) {
  applyRunFormattingPatch((state, node, paragraph2, position) => {
    if (!node.isText) return;
    let { size } = effectiveFont(state, node, paragraph2, position), next = Math.min(1638, Math.max(1, size + delta));
    return Number.isFinite(next) && next !== size ? { fontSize: next } : void 0;
  })(view.state, (tr) => view.dispatch(tr.docChanged ? closeHistory(tr) : tr), view);
}
function targetRange(view) {
  let { from, to, empty, $from } = view.state.selection;
  if (!empty) return { from, to };
  let parent = $from.parent;
  if (!parent.isTextblock) return null;
  let text = parent.textBetween(0, parent.content.size, void 0, "\uFFFC"), start2 = $from.parentOffset, end3 = start2;
  for (; start2 > 0 && WORD.test(text[start2 - 1] ?? ""); ) start2--;
  for (; end3 < text.length && WORD.test(text[end3] ?? ""); ) end3++;
  if (start2 === end3) return null;
  let base = $from.start();
  return { from: base + start2, to: base + end3 };
}
function changeCase(view, mode) {
  if (!view.editable) return false;
  let range = targetRange(view);
  if (!range) return false;
  let edits = [], sentenceStart = true;
  if (view.state.doc.nodesBetween(range.from, range.to, (node, pos) => {
    if (node.isTextblock && (sentenceStart = true), !node.isText) return;
    let from2 = Math.max(pos, range.from), to2 = Math.min(pos + node.nodeSize, range.to), slice = node.text.slice(from2 - pos, to2 - pos), text = transformCase(slice, mode, sentenceStart);
    sentenceStart = /[.!?]\s*$/.test(slice), text !== slice && edits.push({ from: from2, to: to2, text, marks: node.marks });
  }), !edits.length) return false;
  let tr = view.state.tr;
  for (let edit of edits.reverse())
    tr = tr.replaceWith(edit.from, edit.to, schema.text(edit.text, edit.marks));
  let { from, to, empty } = view.state.selection, caret = Math.min(from, tr.doc.content.size);
  return view.dispatch(
    tr.setSelection(
      TextSelection.create(
        tr.doc,
        empty ? caret : tr.mapping.map(from, -1),
        empty ? caret : tr.mapping.map(to, 1)
      )
    )
  ), true;
}

// src/docx/indent-commands.ts
var TWIPS_PER_INCH = 1440, MAX_INCHES = 22;
function indentAttr(attrs, side) {
  return side === "left" ? attrs.indentStartTwips != null ? "indentStartTwips" : "indentLeftTwips" : attrs.indentEndTwips != null ? "indentEndTwips" : "indentRightTwips";
}
function paragraphPositions(state) {
  let positions = [];
  return state.doc.nodesBetween(state.selection.from, state.selection.to, (node, pos) => {
    node.type.name === "paragraph" && positions.push(pos);
  }), !positions.length && state.selection.$from.parent.type.name === "paragraph" && positions.push(state.selection.$from.before()), positions;
}
function setIndent(view, side, inches) {
  if (!view.editable || !Number.isFinite(inches)) return false;
  let twips2 = Math.round(Math.min(MAX_INCHES, Math.max(0, inches)) * TWIPS_PER_INCH), tr = view.state.tr;
  for (let pos of paragraphPositions(view.state)) {
    let node = tr.doc.nodeAt(pos);
    node && (tr = tr.setNodeMarkup(pos, void 0, {
      ...node.attrs,
      [indentAttr(node.attrs, side)]: twips2
    }));
  }
  return tr.docChanged ? (view.dispatch(tr), true) : false;
}
function indentInches(state, side) {
  let values = new Set(
    paragraphPositions(state).map((pos) => {
      let attrs = state.doc.nodeAt(pos)?.attrs ?? {};
      return Number(attrs[indentAttr(attrs, side)] ?? 0) / TWIPS_PER_INCH;
    })
  );
  return values.size === 1 ? [...values][0] ?? 0 : null;
}
function syncIndentInputs(toolbar, state) {
  for (let [label, side] of [
    ["Indent left", "left"],
    ["Indent right", "right"]
  ]) {
    let input = findLocalizedControl(toolbar, label);
    if (!input || document.activeElement === input) continue;
    let value = indentInches(state, side);
    input.value = value === null ? "" : String(Math.round(value * 100) / 100);
  }
}
function sortParagraphs(view, order, locale) {
  if (!view.editable) return false;
  let { doc, selection } = view.state, items = [], from = -1, to = -1, unsortable = false;
  if (doc.forEach((node, offset) => {
    let end3 = offset + node.nodeSize;
    if (!(end3 <= selection.from || offset >= selection.to)) {
      if (node.type.name !== "paragraph") {
        unsortable = true;
        return;
      }
      from < 0 && (from = offset), to = end3, items.push(node);
    }
  }), unsortable || items.length < 2) return false;
  let collator = new Intl.Collator(locale, { numeric: true, sensitivity: "base" }), sorted = [...items].sort(
    (a, b) => collator.compare(a.textContent, b.textContent) * (order === "ascending" ? 1 : -1)
  );
  if (sorted.every((node, index) => node === items[index])) return false;
  let tr = view.state.tr.replaceWith(from, to, sorted);
  return view.dispatch(
    closeHistory(
      tr.setSelection(TextSelection.create(tr.doc, from + 1, Math.max(from + 1, to - 1)))
    )
  ), true;
}

// src/docx/editor-commands.ts
var marks = {
  bold: toggleFormat("bold"),
  italic: toggleFormat("italic"),
  underline: toggleFormat("underline"),
  strike: toggleFormat("strike")
}, editorUndo = (state, dispatch, view) => wordYjsPluginKey.getState(state) ? wordYjsUndo(state, dispatch, view) : undo(state, dispatch, view), editorRedo = (state, dispatch, view) => wordYjsPluginKey.getState(state) ? wordYjsRedo(state, dispatch, view) : redo(state, dispatch, view), editable = (command) => (state, dispatch, view) => view?.editable === false ? false : command(state, dispatch, view);
function runIfEditable(view, action) {
  return view?.editable && action(view), true;
}
function alignBindings() {
  let bind = (value) => (_state, _dispatch, view) => runIfEditable(view, (v) => runRibbonCommand(v, { type: "align", value }));
  return {
    "Mod-l": bind("left"),
    "Mod-e": bind("center"),
    "Mod-r": bind("right"),
    "Mod-j": bind("justify")
  };
}
var editorBindings = {
  "Mod-z": editorUndo,
  "Mod-y": editorRedo,
  "Mod-Shift-z": editorRedo,
  "Mod-b": marks.bold,
  "Mod-i": marks.italic,
  "Mod-u": marks.underline,
  "Mod-Shift-k": (_state, _dispatch, view) => runIfEditable(view, (v) => applyFontFormat(v, { smallCaps: true })),
  "Shift-Enter": insertWordHardBreak,
  Enter: chainCommands(
    exitListOnEmptyEnter,
    expectDefined(baseKeymap.Enter, "the base Enter command")
  ),
  Tab: chainCommands(indentListItem, cellTab(1)),
  "Shift-Tab": chainCommands(outdentListItem, cellTab(-1)),
  "Mod-Enter": insertPageBreak,
  [INSERT_COLUMN_BREAK_BINDING]: insertColumnBreak,
  "Ctrl-Shift-Enter": insertColumnBreak,
  ...alignBindings(),
  "Ctrl-[": (_state, _dispatch, view) => runIfEditable(view, (v) => adjustFontSizeOnePoint(v, -1)),
  "Ctrl-]": (_state, _dispatch, view) => runIfEditable(view, (v) => adjustFontSizeOnePoint(v, 1)),
  "Mod-Shift-.": (_state, _dispatch, view) => runIfEditable(view, (v) => stepFontSize(v, "grow")),
  "Mod-Shift-,": (_state, _dispatch, view) => runIfEditable(view, (v) => stepFontSize(v, "shrink")),
  "Mod-=": (_state, _dispatch, view) => runIfEditable(view, (v) => toggleVerticalAlign(v, "subscript")),
  "Mod-Shift-=": (_state, _dispatch, view) => runIfEditable(view, (v) => toggleVerticalAlign(v, "superscript")),
  "Ctrl-Shift-Space": (_state, _dispatch, view) => runIfEditable(view, (v) => insertPlainText(v, "\xA0")),
  "Mod-Space": (_state, _dispatch, view) => runIfEditable(view, clearFormatting)
};
function editorKeymap(showSearch, getModel) {
  let shortcuts2 = Object.fromEntries(
    Object.entries({ ...baseKeymap, ...editorBindings }).map(([key3, command]) => [
      key3,
      editable(command)
    ])
  );
  return keymap({
    ...shortcuts2,
    ...getModel && {
      Enter: editable(
        chainCommands(
          exitListOnEmptyEnter,
          splitWithFollowingStyle(getModel),
          expectDefined(baseKeymap.Enter, "the base Enter command")
        )
      )
    },
    "Mod-f": () => (showSearch(), true)
  });
}
function runRibbonCommand(view, action, nextId) {
  view.editable && (action.type === "paragraphDirection" || action.type === "language" || action.type === "runRtl" ? applyMultilingualAction(view, action) : action.type === "format" ? action.key === "superscript" || action.key === "subscript" ? toggleVerticalAlign(view, action.key) : action.key === "characterBorder" ? toggleCharacterBorder(view) : marks[action.key](view.state, view.dispatch, view) : action.type === "align" ? applyParagraphFormat(view, { align: action.value }) : action.type === "history" ? (action.key === "undo" ? editorUndo : editorRedo)(view.state, view.dispatch, view) : action.type === "font" ? action.key === "highlight" ? applyHighlight(view, action.value) : action.key === "color" ? applyFontColor(view, action.value, action.theme) : applyFont(view, action.key, action.value) : action.type === "underlineColor" ? applyUnderlineColor(view, action.value, action.theme) : action.type === "tableEdit" && !nextId ? executeTableCommand(view, action.key) : action.type === "sort" ? sortParagraphs(
    view,
    action.order,
    view.dom.closest("[lang]")?.getAttribute("lang") ?? void 0
  ) : action.type === "blankPage" ? (insertPageBreak(view.state, view.dispatch, view), insertPageBreak(view.state, view.dispatch, view)) : action.type === "shading" ? setShading(view, action.value === "none" ? null : action.value, action.theme) : action.type === "borders" ? tableBorderContext(view.state) && action.preset !== "horizontal" ? setCellBorders(view, action.preset) : setBorders(view, action.preset) : action.type === "indent" ? setIndent(view, action.side, action.inches) : action.type === "insertSymbol" ? insertPlainText(view, action.value) : action.type === "dropCap" ? setDropCap(view, action.value) : action.type === "insertDateTime" ? insertPlainText(
    view,
    formatDateTime(
      action.value,
      view.dom.closest("[lang]")?.getAttribute("lang") ?? navigator.language
    )
  ) : action.type === "changeCase" ? changeCase(view, action.value) : action.type === "fontStep" ? stepFontSize(view, action.direction) : action.type === "clear" ? clearFormatting(view) : action.type === "table" ? insertTable(view, nextId, {
    ...action.rows === void 0 ? {} : { rows: action.rows },
    ...action.columns === void 0 ? {} : { columns: action.columns }
  }) : action.type === "insertBreak" ? insertBreakCommand(action.kind)(view.state, view.dispatch, view) : action.type === "paragraph" && updateParagraphs(view, action.key, action.value));
}

// src/docx/content-control-calendar.ts
var sameDay = (a, b) => a.getFullYear() === b.getFullYear() && a.getMonth() === b.getMonth() && a.getDate() === b.getDate();
function calendarDays(year, month) {
  let first = new Date(year, month, 1), start2 = new Date(year, month, 1 - first.getDay());
  return Array.from(
    { length: 42 },
    (_, i) => new Date(start2.getFullYear(), start2.getMonth(), start2.getDate() + i)
  );
}
function openCalendarPopover(anchor, selected, language, choose) {
  let locale = localeOf(anchor), today = /* @__PURE__ */ new Date(), shown = new Date((selected ?? today).getFullYear(), (selected ?? today).getMonth(), 1), names = (options, date) => {
    try {
      return new Intl.DateTimeFormat(language, options).format(date);
    } catch {
      return new Intl.DateTimeFormat("en-US", options).format(date);
    }
  }, pop = document.createElement("div");
  pop.className = "ribbon-popover sdt-calendar", pop.setAttribute("role", "dialog"), pop.setAttribute("aria-label", translate(locale, "Date picker"));
  let head = document.createElement("div");
  head.className = "sdt-calendar-head";
  let previous = document.createElement("button");
  previous.type = "button", previous.textContent = "\u2039", previous.setAttribute("aria-label", translate(locale, "Previous month"));
  let next = document.createElement("button");
  next.type = "button", next.textContent = "\u203A", next.setAttribute("aria-label", translate(locale, "Next month"));
  let title = document.createElement("span");
  title.setAttribute("aria-live", "polite"), head.append(previous, title, next);
  let grid = document.createElement("div");
  grid.className = "sdt-calendar-grid", grid.setAttribute("role", "grid");
  let foot = document.createElement("div");
  foot.className = "sdt-calendar-foot";
  let todayButton = document.createElement("button");
  todayButton.type = "button", todayButton.textContent = translate(locale, "Today"), foot.append(todayButton), pop.append(head, grid, foot);
  for (let control of [previous, next, todayButton])
    control.addEventListener("mousedown", (event) => event.preventDefault());
  let done = (date) => {
    choose(date), closeRibbonPopover();
  }, paint = () => {
    title.textContent = names({ month: "long", year: "numeric" }, shown);
    let week = Array.from({ length: 7 }, (_, i) => {
      let cell = document.createElement("span");
      return cell.textContent = names({ weekday: "narrow" }, new Date(2024, 0, 7 + i)), cell.setAttribute("role", "columnheader"), cell;
    }), days = calendarDays(shown.getFullYear(), shown.getMonth()).map((date) => {
      let day = document.createElement("button");
      day.type = "button", day.textContent = String(date.getDate()), day.dataset.date = `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, "0")}-${String(date.getDate()).padStart(2, "0")}`, day.setAttribute("role", "gridcell"), day.setAttribute("aria-label", names({ dateStyle: "full" }, date)), day.classList.toggle("outside", date.getMonth() !== shown.getMonth()), day.classList.toggle("today", sameDay(date, today));
      let isSelected = !!(selected && sameDay(date, selected));
      return day.classList.toggle("selected", isSelected), isSelected && day.setAttribute("aria-selected", "true"), day.addEventListener("mousedown", (event) => event.preventDefault()), day.addEventListener("click", () => done(date)), day;
    });
    grid.replaceChildren(...week, ...days);
  };
  previous.addEventListener("click", () => {
    shown = new Date(shown.getFullYear(), shown.getMonth() - 1, 1), paint();
  }), next.addEventListener("click", () => {
    shown = new Date(shown.getFullYear(), shown.getMonth() + 1, 1), paint();
  }), todayButton.addEventListener("click", () => done(/* @__PURE__ */ new Date())), paint(), mountPopover(anchor, pop, anchor);
}
var SVG = "http://www.w3.org/2000/svg", num = (value) => String(Number(value.toFixed(3))), pt = (value) => `${num(value)}pt`;
function svgElement(doc, name, attributes) {
  let element = doc.createElementNS(SVG, name);
  for (let [key3, value] of Object.entries(attributes)) element.setAttribute(key3, value);
  return element;
}
function end(edge, side) {
  let d = contentControlTagStyle.edgeDepthPt, h = contentControlTagMetrics.boxHeightPt, bow = edge === "start" ? -1 : 1, x = edge === "start" ? d : 0, down = tagEdgeArc(x, 0, h, bow), up = tagEdgeArc(x, h, 0, bow), path = (commands, closed = false) => tagPathData(commands, { closed });
  if (!(edge === "start" == (side === "right"))) return { fill: path([["M", x, h], up], true), line: path([["M", x, 0], down]) };
  let other = d - x;
  return {
    fill: path([["M", other, 0], ["L", x, 0], down, ["L", other, h]], true),
    line: path([["M", other, 0], ["L", x, 0], down, ["L", other, h]])
  };
}
function marker(doc, edge, side) {
  let d = contentControlTagStyle.edgeDepthPt, { arrow, bar } = contentControlTagMarker(edge, d);
  return edge === "start" != (side === "left") ? [] : [
    svgElement(doc, "path", {
      class: "dve-sdt-tag-marker",
      d: `M ${arrow.map(([x, y]) => `${num(x)} ${num(y)}`).join(" L ")} Z`
    }),
    svgElement(doc, "rect", {
      class: "dve-sdt-tag-marker",
      x: num(bar.x),
      y: num(bar.y),
      width: num(bar.width),
      height: num(bar.height)
    })
  ];
}
function tagEnds(doc, edge, inline) {
  let { edgeDepthPt: d, strokeWidthPt } = contentControlTagStyle, h = contentControlTagMetrics.boxHeightPt;
  return ["left", "right"].map((side) => {
    let svg = svgElement(doc, "svg", {
      class: "dve-sdt-tag-end",
      "data-side": side,
      viewBox: `0 ${num(-strokeWidthPt / 2)} ${num(d)} ${num(h + strokeWidthPt)}`,
      overflow: "visible",
      "aria-hidden": "true"
    }), { fill, line } = end(edge, side);
    return svg.append(
      svgElement(doc, "path", { class: "dve-sdt-tag-fill", d: fill }),
      svgElement(doc, "path", { class: "dve-sdt-tag-line", d: line }),
      ...inline ? [] : marker(doc, edge, side)
    ), svg;
  });
}
function tagBoxStyle(edge, inline, exact = false) {
  let metrics = contentControlTagMetrics, style = contentControlTagStyle, labelled3 = edge === "start" || !inline, offset = contentControlTagTitleOffset(edge, !inline), boxHeight = metrics.boxHeightPt + style.strokeWidthPt, baseline = style.titleBaselinePt + style.strokeWidthPt / 2, lineHeight = 2 * baseline - (style.fontAscentEm - style.fontDescentEm) * metrics.fontSizePt, above = metrics.labelRisePt + baseline, below = boxHeight - baseline - metrics.labelRisePt;
  return {
    height: pt(boxHeight),
    lineHeight: pt(lineHeight),
    verticalAlign: pt(metrics.labelRisePt),
    marginTop: pt(exact ? -above : metrics.lineAscentPt - above),
    marginBottom: pt(exact ? -below : metrics.lineDescentPt - below),
    ...labelled3 ? {
      minInlineSize: pt(metrics.minLabelWidthPt),
      paddingInline: `${pt(offset)} ${pt(metrics.labelPaddingPt - offset)}`
    } : {
      minInlineSize: pt(style.inlineEndOutlinePt),
      marginInlineEnd: pt(metrics.inlineEndWidthPt - style.inlineEndOutlinePt)
    }
  };
}

// src/docx/content-control-tag-widgets.ts
function paragraphEdge(doc, position, edge) {
  let node = edge === "start" ? doc.nodeAt(position) : doc.resolve(position).nodeBefore;
  if (!node) return;
  let start2 = edge === "start" ? position : position - node.nodeSize;
  for (; !node.isTextblock; ) {
    let child = edge === "start" ? node.firstChild : node.lastChild;
    if (!child) return;
    start2 += 1 + (edge === "start" ? 0 : node.content.size - child.nodeSize), node = child;
  }
  return edge === "start" ? start2 + 1 : start2 + node.nodeSize - 1;
}
function tagParagraph(doc, position) {
  let { attrs } = doc.resolve(position).parent;
  return {
    exact: attrs.lineSpacingRule === "exact" && Number.isSafeInteger(attrs.lineSpacingTwips),
    rtl: attrs.direction === "rtl"
  };
}
function tagWidget(doc, position, edge, title, side, inline) {
  let { exact, rtl } = tagParagraph(doc, position);
  return Decoration.widget(
    position,
    (view) => {
      let tag = view.dom.ownerDocument.createElement("span");
      tag.className = "dve-sdt-tag", tag.dataset.tagEdge = edge, tag.dataset.tagTitle = title, inline && (tag.dataset.inlineTag = ""), rtl && (tag.dataset.tagDirection = "rtl"), tag.setAttribute("aria-hidden", "true");
      let metrics = contentControlTagMetrics;
      return Object.assign(tag.style, {
        fontFamily: cssFontStack(metrics.fontFamily),
        fontSize: `${metrics.fontSizePt}pt`,
        ...tagBoxStyle(edge, inline, exact)
      }), tag.append(...tagEnds(tag.ownerDocument, edge, inline)), tag;
    },
    {
      side,
      edge,
      title,
      inline,
      marks: [],
      key: JSON.stringify([edge, title, side, inline, exact, rtl]),
      ignoreSelection: true
    }
  );
}
function contentControlTagWidgets(doc) {
  let spans = everyControlSpan(doc), tagged = spans.filter((span) => span.control.appearance === "tags");
  if (!tagged.length) return DecorationSet.empty;
  let inline = spans.filter((span) => span.level === "inline"), widgets = [];
  for (let { spans: parts, from, to } of controlOccurrences(doc, tagged, inline)) {
    let first = parts[0];
    if (!first) continue;
    let isInline = first.level === "inline", start2 = isInline ? from : paragraphEdge(doc, from, "start"), end3 = isInline ? to : paragraphEdge(doc, to, "end");
    if (start2 === void 0 || end3 === void 0) continue;
    let title = (first.control.alias ?? "").replace(/\s+/g, " ").trim(), openSide = isInline ? 0.5 : -2 + 1 / (start2 - from + 1), closeSide = isInline ? -0.5 : 2 - 1 / (to - end3 + 1);
    widgets.push(
      tagWidget(doc, start2, "start", title, openSide, isInline),
      tagWidget(doc, end3, "end", isInline ? "" : title, closeSide, isInline)
    );
  }
  return DecorationSet.create(doc, widgets);
}
function inlineTagsAt(widgets, pos) {
  return widgets.find(pos, pos, (spec) => spec.inline === true);
}
function widgetsWithCaretInside(doc, widgets, pos, edge) {
  let widget = inlineTagsAt(widgets, pos).find(({ spec }) => spec.edge === edge);
  if (!widget) return widgets;
  let side = edge === "start" ? -0.25 : 0.25;
  return widgets.remove([widget]).add(doc, [tagWidget(doc, pos, edge, widget.spec.title, side, true)]);
}

// src/docx/content-control-tag-caret.ts
var controlMark = (mark2) => mark2.type.name === "contentControl", markAt = ($pos, edge) => (edge === "start" ? $pos.nodeAfter : $pos.nodeBefore)?.marks.find(controlMark), opposite = (edge) => edge === "start" ? "end" : "start";
function inlineCaretSide(widgets, selection, prior, clicked) {
  if (!selection.empty || !(selection instanceof TextSelection)) return;
  let $pos = selection.$head, tags = inlineTagsAt(widgets, $pos.pos), has = (edge) => tags.some(({ spec }) => spec.edge === edge);
  if (tags.length) {
    if (clicked && has(clicked)) return clicked;
    if (prior?.state.selection instanceof TextSelection && prior.state.selection.empty) {
      let { $head } = prior.state.selection, { inside } = prior;
      if (isWordYjsRemoteTransaction(prior.tr)) {
        if (!inside || !has(inside)) return;
        let id = controlOfMark(markAt($head, inside))?.id;
        return id !== void 0 && controlOfMark(markAt($pos, inside))?.id === id ? inside : void 0;
      }
      let previous = prior.tr.mapping.map($head.pos, -1), followed = prior.tr.mapping.map($head.pos, 1);
      if ((previous === $pos.pos || followed === $pos.pos) && inside && has(inside)) return inside;
      if (previous !== $pos.pos && $pos.sameParent($pos.doc.resolve(previous))) {
        let edge = previous > $pos.pos ? "start" : "end", approach = markAt($head, opposite(edge)), target = markAt($pos, edge);
        if (target && has(edge) && approach?.eq(target)) return edge;
      }
    }
  }
}
function inlineCaretMarks(widgets, inside, state) {
  let { selection, storedMarks } = state;
  if (!selection.empty || !(selection instanceof TextSelection)) return;
  let $pos = selection.$head, edges2 = inlineTagsAt(widgets, $pos.pos);
  if (!edges2.length) return;
  let current2 = storedMarks ?? $pos.marks(), mark2 = current2.find(controlMark), belongsToEdge = ({ spec }) => {
    let edge = spec.edge, edgeMark = edge === "start" || edge === "end" ? markAt($pos, edge) : void 0;
    return edgeMark && mark2?.eq(edgeMark);
  }, desired = inside ? markAt($pos, inside) : edges2.some(belongsToEdge) ? void 0 : mark2;
  if (mark2 === desired || mark2 && desired && mark2.eq(desired)) return;
  let keep = mark2 ? mark2.removeFromSet(current2) : current2;
  return state.tr.setStoredMarks(desired ? desired.addToSet(keep) : keep);
}

// src/docx/content-control-view.ts
function controlOfElement(target) {
  let el = target?.closest?.("[data-sdt]");
  if (!el?.dataset.sdt) return null;
  try {
    return { control: JSON.parse(el.dataset.sdt), el };
  } catch {
    return null;
  }
}
function positionOf(view, el) {
  if (el.isConnected)
    try {
      return view.posAtDOM(el, 0);
    } catch {
      return;
    }
}
function operate(view, control, el, event) {
  if (!canEditControlContent(control)) return control.kind === "checkbox";
  if (control.kind === "checkbox") {
    let tr = toggleCheckboxControl(view.state, control.id, positionOf(view, el));
    return tr && view.dispatch(tr), true;
  }
  let box = el.getBoundingClientRect(), onArrow = event.clientX > box.right - 24;
  if ((control.kind === "dropDownList" || control.kind === "comboBox" && onArrow) && control.items?.length) {
    let items = control.items.map((item) => item.display);
    return openListPopover(el, items, el.textContent ?? "", false, (display) => {
      let index = items.indexOf(display), tr = index >= 0 ? chooseListItem(view.state, control.id, index, positionOf(view, el)) : void 0;
      tr && view.dispatch(tr), view.focus();
    }), true;
  }
  return control.kind === "date" ? (openCalendarPopover(el, controlDate(control), control.dateLocale ?? "en-US", (date) => {
    let tr = chooseDate(view.state, control.id, date, positionOf(view, el));
    tr && view.dispatch(tr), view.focus();
  }), true) : false;
}
var changesTagBoxes = (tr) => tr.steps.some(
  (step) => step instanceof AttrStep && (step.attr === "lineSpacingRule" || step.attr === "lineSpacingTwips" || step.attr === "direction")
);
function contentControlViewPlugin() {
  let plugin = new Plugin({
    state: {
      init: (_config, state) => {
        let widgets = contentControlTagWidgets(state.doc);
        return { widgets, inside: inlineCaretSide(widgets, state.selection) };
      },
      apply: (tr, tags, state) => {
        let { widgets: previous } = tags, hasTags = previous !== DecorationSet.empty, widgets = changesContentControlTags(tr, hasTags) || hasTags && changesTagBoxes(tr) ? contentControlTagWidgets(tr.doc) : tr.docChanged && hasTags ? previous.map(tr.mapping, tr.doc) : previous;
        if (widgets === DecorationSet.empty && !hasTags) return tags;
        let inside = inlineCaretSide(
          widgets,
          tr.selection,
          { tr, state, inside: tags.inside },
          tr.getMeta(plugin)
        );
        return { widgets, inside };
      }
    },
    appendTransaction: (_trs, _previous, state) => {
      let tags = plugin.getState(state);
      return tags && tags.widgets !== DecorationSet.empty ? inlineCaretMarks(tags.widgets, tags.inside, state) : void 0;
    },
    props: {
      decorations(state) {
        let value = plugin.getState(state), widgets = value?.widgets ?? DecorationSet.empty, tags = value?.inside ? widgetsWithCaretInside(state.doc, widgets, state.selection.from, value.inside) : widgets, active2 = controlAtSelection(state);
        if (!active2) return tags;
        if (active2.level === "inline")
          return tags.add(state.doc, [
            Decoration.inline(active2.from, active2.to, { class: "dve-sdt-active" })
          ]);
        if (active2.level === "cell")
          return tags.add(state.doc, [
            Decoration.node(active2.from, active2.to, { class: "dve-sdt-active" })
          ]);
        let decorations2 = [];
        return state.doc.nodesBetween(active2.from, active2.to, (node, pos) => (node.type.name === "paragraph" && node.attrs.contentControl?.id === active2.control.id && decorations2.push(
          Decoration.node(pos, pos + node.nodeSize, { class: "dve-sdt-active" })
        ), node.type.name !== "paragraph")), tags.add(state.doc, decorations2);
      },
      handleDOMEvents: {
        mousedown(view, event) {
          if (event.button !== 0 || !(event.target instanceof HTMLElement)) return false;
          let tag = event.target.closest(".dve-sdt-tag");
          if (!tag) return false;
          event.preventDefault();
          let pos = view.posAtDOM(tag, 0), tr = view.state.tr.setSelection(TextSelection.create(view.state.doc, pos)), edge = tag.dataset.tagEdge;
          return tag.hasAttribute("data-inline-tag") && (edge === "start" || edge === "end") && tr.setMeta(plugin, edge), view.dispatch(tr), view.focus(), true;
        }
      },
      handleClick(view, _pos, event) {
        if (!view.editable) return false;
        let found = controlOfElement(event.target);
        return found ? operate(view, found.control, found.el, event) : false;
      }
    }
  });
  return plugin;
}
function markerPosition(view, el) {
  let near = view.posAtDOM(el, 0);
  return [near, near - 1].find((pos) => pos >= 0 && view.nodeDOM(pos) === el);
}
function operate2(view, el) {
  let pos = markerPosition(view, el);
  if (pos === void 0) return false;
  let field2 = formFieldOfNode(view.state.doc.nodeAt(pos));
  if (!field2 || field2.enabled === false || formFieldLocked(view.state, pos)) return !!field2;
  if (field2.kind === "checkbox") {
    let tr = toggleFormCheckboxAt(view.state, pos);
    return tr && view.dispatch(tr), true;
  }
  let entries = field2.dropDown?.entries ?? [];
  return field2.kind !== "dropDown" || !entries.length ? false : (openListPopover(el, entries, formDropDownIndex(field2) ?? -1, false, (_entry, index) => {
    let at = el.isConnected ? markerPosition(view, el) : void 0, tr = at === void 0 ? void 0 : selectFormDropDownAt(view.state, at, index);
    tr && view.dispatch(tr), view.focus();
  }), true);
}
function keyEdits(view, key3) {
  let tr;
  return key3 === " " ? tr = view.state.tr.insertText(" ") : splitBlock(view.state, (split) => tr = split), !!tr && view.state.plugins.every(
    (plugin) => plugin.spec.filterTransaction?.call(plugin, tr, view.state) ?? true
  );
}
function browserCaret(view) {
  let selection = view.root.getSelection?.() ?? document.getSelection(), node = selection?.focusNode;
  if (!(!node || !view.dom.contains(node)))
    try {
      return view.posAtDOM(node, selection.focusOffset);
    } catch {
      return;
    }
}
function operateFromKey(view, event) {
  if (event.ctrlKey || event.metaKey || event.shiftKey) return false;
  let list = event.altKey && event.key === "ArrowDown", press = !event.altKey && (event.key === " " || event.key === "Enter");
  if (!list && !press || !view.state.selection.empty) return false;
  let pos = formFieldBeside(view.state.doc, view.state.selection.from);
  if (pos === void 0 || list && formFieldOfNode(view.state.doc.nodeAt(pos))?.kind !== "dropDown") return false;
  let caret = browserCaret(view);
  if (caret !== void 0 && formFieldBeside(view.state.doc, caret) !== pos || press && keyEdits(view, event.key)) return false;
  let el = view.nodeDOM(pos);
  return el instanceof HTMLElement && operate2(view, el);
}
function formFieldViewPlugin(model) {
  return new Plugin({
    props: {
      attributes: () => ({
        "data-form-shading": model().formFieldShading === false ? "off" : "on"
      }),
      handleClick(view, _pos, event) {
        if (!view.editable) return false;
        let el = event.target?.closest?.(".dve-form-field");
        return el ? operate2(view, el) : false;
      },
      handleKeyDown: (view, event) => view.editable && operateFromKey(view, event)
    }
  });
}
var key = new PluginKey("docx-editable-regions");
function editableRegionViewPlugin(protection, user, enabled = () => true) {
  return new Plugin({
    key,
    props: {
      decorations(state) {
        let restriction = editRestrictionOf(protection());
        if (!restriction || restriction === "trackedChanges" || !enabled()) return null;
        let decorations2 = editableRanges(state, user()).filter((range) => range.to > range.from).map(
          (range) => Decoration.inline(range.from, range.to, { class: "dve-editable-region" })
        );
        return decorations2.length ? DecorationSet.create(state.doc, decorations2) : null;
      }
    }
  });
}
function resolvedTabStops(paragraph2, model) {
  let catalog = model?.paragraphStyles;
  return catalog ? resolveParagraphFormatting({ ...paragraph2 }, catalog).tabStops ?? [] : (paragraph2.tabStops ?? []).filter((stop) => stop.align !== "clear");
}
function resolvedNodeTabStops(attrs, model) {
  let style = typeof attrs.style == "string" && attrs.style ? attrs.style : void 0, tabStops = attrs.tabStops ?? void 0;
  return resolvedTabStops(
    { ...style ? { style } : {}, ...tabStops ? { tabStops } : {} },
    model
  );
}
var key2 = new PluginKey("dve-tab-stops"), MAX_PASSES = 4, stopsOf = (paragraph2, model) => resolvedNodeTabStops(paragraph2.attrs, model).map((stop) => ({
  posPx: stop.posTwips / 15,
  align: stop.align,
  ...stop.leader ? { leader: stop.leader } : {}
}));
function textMargin(view, paragraph2, scale) {
  let container = paragraph2.parentElement ?? view.dom, style = getComputedStyle(container);
  return container.getBoundingClientRect().left + (parseFloat(style.paddingLeft) + parseFloat(style.borderLeftWidth || "0")) * scale;
}
var tabbed = /* @__PURE__ */ new WeakMap();
function hasTab(node) {
  let known = tabbed.get(node);
  return known === void 0 && tabbed.set(node, known = node.textContent.includes("	")), known;
}
function measureTabs(view, model) {
  let boxes = [], rect = view.dom.getBoundingClientRect(), scale = view.dom.offsetWidth ? rect.width / view.dom.offsetWidth : 1;
  return view.state.doc.descendants((node, pos) => {
    if (!hasTab(node)) return false;
    if (!node.isTextblock) return true;
    let dom = view.nodeDOM(pos);
    if (!(dom instanceof HTMLElement)) return false;
    let margin = textMargin(view, dom, scale), stops = stopsOf(node, model), tabs = [];
    node.forEach((child, offset) => {
      if (!child.isText) return;
      let text = child.text ?? "";
      for (let index = text.indexOf("	"); index >= 0; index = text.indexOf("	", index + 1))
        tabs.push(pos + 1 + offset + index);
    });
    let end3 = pos + node.nodeSize - 1;
    return tabs.forEach((tab, index) => {
      let start2 = view.coordsAtPos(tab, 1), after = view.coordsAtPos(tab + 1, 1), segmentEnd = view.coordsAtPos(tabs[index + 1] ?? end3, -1), followingPx = Math.abs(segmentEnd.top - after.top) < 2 ? (segmentEnd.left - after.left) / scale : 0, placement = placeTab(
        (start2.left - margin) / scale,
        stops,
        void 0,
        Math.max(0, followingPx),
        Math.max(0, followingPx)
      );
      boxes.push({
        pos: tab,
        widthPx: Math.round(placement.widthPx * 10) / 10,
        ...placement.leader ? { leader: placement.leader } : {}
      });
    }), false;
  }), boxes;
}
function decorations(state, boxes) {
  return DecorationSet.create(
    state.doc,
    boxes.map(
      (box) => Decoration.inline(
        box.pos,
        box.pos + 1,
        {
          class: box.leader ? `dve-tab dve-tab-leader-${box.leader}` : "dve-tab",
          style: `width:${box.widthPx}px`
        },
        { widthPx: box.widthPx, leader: box.leader }
      )
    )
  );
}
function sameBoxes(set, boxes, state) {
  let current2 = set.find(0, state.doc.content.size);
  return current2.length === boxes.length && current2.every((decoration, index) => {
    let box = boxes[index];
    if (!box) return false;
    let spec = decoration.spec;
    return decoration.from === box.pos && spec.widthPx === box.widthPx && spec.leader === box.leader;
  });
}
function tabStopsPlugin(model) {
  return new Plugin({
    key: key2,
    state: {
      init: () => DecorationSet.empty,
      apply: (tr, set) => tr.getMeta(key2) ?? set.map(tr.mapping, tr.doc)
    },
    props: { decorations: (state) => key2.getState(state) },
    view(view) {
      let frame = 0, passes = 0, measure = () => {
        if (frame = 0, !view.dom.isConnected || passes >= MAX_PASSES) return;
        let boxes;
        try {
          boxes = measureTabs(view, model?.());
        } catch {
          return;
        }
        let set = key2.getState(view.state) ?? DecorationSet.empty;
        sameBoxes(set, boxes, view.state) || (passes++, view.dispatch(
          view.state.tr.setMeta(key2, decorations(view.state, boxes)).setMeta("addToHistory", false)
        ));
      }, schedule = () => {
        !frame && typeof requestAnimationFrame == "function" && (frame = requestAnimationFrame(measure));
      };
      return schedule(), {
        update(next, previous) {
          let changed = next.state.doc !== previous.doc;
          changed && (passes = 0), (changed || key2.getState(next.state) !== key2.getState(previous)) && schedule();
        },
        destroy() {
          frame && cancelAnimationFrame(frame);
        }
      };
    }
  });
}
var STYLES = {
  footnote: { text: "FootnoteText", reference: "FootnoteReference" },
  endnote: { text: "EndnoteText", reference: "EndnoteReference" }
};
function nextNoteId(notes, reserved = []) {
  let used = [...(notes ?? []).map((note) => note.id), ...reserved].map(Number).filter(Number.isFinite);
  return String(Math.max(0, ...used) + 1);
}
function specialNoteIds(model, kind) {
  let stories = kind === "footnote" ? model.footnoteSeparators : void 0;
  return Object.values(stories ?? {}).flatMap((note) => note ? [note.id] : []);
}
function referenceFormatting(model, kind) {
  let style = STYLES[kind].reference;
  return {
    verticalAlign: "superscript",
    ...model.characterStyles?.styles[style] ? { style } : {}
  };
}
function createNote(model, kind, body) {
  let key3 = kind === "footnote" ? "footnotes" : "endnotes", id = nextNoteId(model[key3], specialNoteIds(model, kind)), formatting = referenceFormatting(model, kind), textStyle = STYLES[kind].text, paragraph2 = {
    type: "paragraph",
    id: `${kind === "footnote" ? "fn" : "en"}${id}-p0`,
    runs: [{ text: "", noteMark: kind, ...formatting }, { text: " " }],
    ...model.paragraphStyles?.styles[textStyle] ? { style: textStyle } : {}
  }, [first, ...rest] = body ?? [];
  if (first) {
    let runs = first.runs;
    /^\s/.test(runs[0]?.text ?? "") && paragraph2.runs.pop(), paragraph2.runs.push(...runs);
  }
  let note = {
    id,
    blocks: [
      { ...paragraph2, ...first, id: paragraph2.id, runs: paragraph2.runs },
      ...rest.map((block, i) => ({ ...block, id: `${paragraph2.id.slice(0, -1)}${i + 1}` }))
    ]
  };
  return { key: key3, note, format: JSON.stringify(formatting) };
}
function insertNote(view, model, kind) {
  let { note, key: key3, format } = createNote(model, kind), { id } = note, next = { ...model, [key3]: [...model[key3] ?? [], note] }, reference = schema.nodes.noteReference.create({
    kind,
    id,
    number: 1,
    format
  });
  return view.dispatch(
    view.state.tr.replaceSelectionWith(reference, false).setDocAttribute("noteParts", notePartsJson(next)).scrollIntoView()
  ), { model: next, id };
}
function noteReferenceAtSelection(view) {
  let { $from, empty } = view.state.selection;
  if (empty) {
    for (let node of [$from.nodeAfter, $from.nodeBefore])
      if (node?.type === schema.nodes.noteReference)
        return {
          kind: node.attrs.kind === "endnote" ? "endnote" : "footnote",
          id: String(node.attrs.id)
        };
  }
}
function convertNotesInView(view, model, selection, reservedIds) {
  let parts = restoreNoteParts(view.state.doc.attrs.noteParts, model), plan = planNoteConversion(parts, selection, model, reservedIds);
  if (!plan.moved.size) return plan;
  let tr = view.state.tr;
  return view.state.doc.descendants((node, pos) => {
    if (node.type !== schema.nodes.noteReference) return true;
    let run = inlineNodeRun(node), next = run && retargetNoteReference(run, plan, model);
    if (next && next !== run) {
      let [replacement] = runToInlineNodes(next, schema);
      replacement && tr.setNodeMarkup(pos, void 0, replacement.attrs);
    }
    return false;
  }), view.dispatch(tr.step(new NotePartsStep(notePartsJson(plan))).scrollIntoView()), plan;
}
function noteNumberingPlugin() {
  return new Plugin({
    appendTransaction(transactions, _oldState, state) {
      if (!transactions.some((transaction) => transaction.docChanged)) return null;
      let counters = { footnote: 0, endnote: 0 }, formats = {
        footnote: state.doc.attrs.footnoteNumFmt ?? "decimal",
        endnote: state.doc.attrs.endnoteNumFmt ?? "lowerRoman"
      }, tr = state.tr;
      return state.doc.descendants((node, pos) => {
        if (node.type !== schema.nodes.noteReference) return true;
        if (typeof node.attrs.customMark == "string") return false;
        let kind = node.attrs.kind, number2 = (counters[kind] ?? 0) + 1;
        counters[kind] = number2;
        let label = formatNoteNumber(number2, formats[kind]);
        return node.attrs.number !== number2 && tr.setNodeAttribute(pos, "number", number2), node.attrs.label !== label && tr.setNodeAttribute(pos, "label", label), false;
      }), tr.docChanged ? tr.setMeta(DERIVED_TRANSACTION_META, true) : null;
    }
  });
}
function documentListLabels(doc, inputs, project, onSectionBreak) {
  let paragraphs = [];
  return doc.descendants((node) => {
    if (node.type.name !== "paragraph") return;
    let paragraph2 = project(node);
    if (!inputs.sectionBreaks.has(paragraph2.id)) {
      paragraphs.push(paragraph2);
      return;
    }
    if (onSectionBreak(node), !node.childCount) paragraphs.push(paragraph2);
    else {
      let runs = [];
      node.forEach((child) => appendInlineNode$1(runs, child)), paragraphs.push({ ...paragraph2, runs });
    }
  }), computeListLabels({ ...inputs.model, blocks: paragraphs });
}
function movesListCounter(node, paragraph2, labels2, inputs) {
  let catalog = inputs.model.numberingCatalog;
  return labels2.has(paragraph2.id) || inputs.sectionBreaks.has(paragraph2.id) || node.attrs.listLabelText != null || !!(catalog && resolveParagraphNumbering(paragraph2, inputs.model.paragraphStyles, catalog));
}
function listMarkerDisplay(node, paragraph2, label, model, measurer, pictureUrl2) {
  if (!label || paragraph2.direction === "rtl")
    return { css: "", attributes: { "data-list-marker": "" } };
  let mark2 = paragraphMarkRun(paragraph2), format = resolveRunFormatting(mark2, {
    runCatalog: model.characterStyles,
    paragraphCatalog: model.paragraphStyles,
    paragraphStyleId: paragraph2.style
  }), own = label.markerFormat, decoration = listNumberDecoration(format, own), bold = own?.bold ?? format.bold, italic = own?.italic ?? format.italic, font = {
    family: own?.fontFamily ?? format.fontFamily ?? themeFontOf(format, model.theme) ?? "Calibri",
    sizePx: (own?.fontSizeHalfPoints ? own.fontSizeHalfPoints / 2 : format.fontSize ?? 11) * 4 / 3,
    ...bold ? { bold: true } : {},
    ...italic ? { italic: true } : {}
  }, text = displayListLabel(label.text, font.family), color = own?.color ?? (format.colorTheme && model.theme ? resolveThemeColorReference(format.colorTheme, model.theme) : void 0) ?? format.color, safeColor = color && /^#[0-9a-f]{6}$/i.test(color) ? color : "inherit", picture = label.picture, url = picture && pictureUrl2?.(picture.partName, picture.contentType), size = picture && url ? pictureBulletSizePt(picture, font.sizePx * 3 / 4) : void 0, width = size ? size.widthPt * 4 / 3 : measurer.widthOf(text, font), indent = (paragraph2.indentStartTwips ?? paragraph2.indentLeftTwips ?? label.indentLeftTwips ?? 0) / 15, ownFirst = paragraph2.hangingTwips !== void 0 || paragraph2.firstLineTwips !== void 0, hanging = ownFirst ? paragraph2.hangingTwips : label.hangingTwips, first = ownFirst ? paragraph2.firstLineTwips : label.firstLineTwips, anchor = indent + (hanging !== void 0 ? -hanging / 15 : (first ?? 0) / 15), factor = label.alignment === "right" ? 1 : label.alignment === "center" ? 0.5 : 0, end3 = anchor + width * (1 - factor), body = end3, space = label.suffix === "space" ? measurer.widthOf(" ", font) : 0, lead = factor === 1 ? space : 0;
  if (label.suffix === "space" && !lead && (body += space), label.suffix === "tab" && label.legacy)
    body = legacyTextStartPx(anchor, end3, {
      indentPx: (label.legacy.indentTwips ?? 0) / 15,
      spacePx: (label.legacy.spaceTwips ?? 0) / 15
    });
  else if (label.suffix === "tab") {
    let custom = [
      ...resolvedTabStops(paragraph2, model),
      ...label.tabStopTwips !== void 0 ? [{ posTwips: label.tabStopTwips, align: "left" }] : []
    ].filter(
      (stop) => stop.align !== "clear" && stop.align !== "bar" && stop.posTwips / 15 > end3 + 0.5
    ).sort((a, b) => a.posTwips - b.posTwips)[0];
    body = custom ? custom.posTwips / 15 : indent > end3 + 0.5 ? indent : (Math.floor(end3 / 48) + 1) * 48;
  }
  return {
    attributes: {
      "data-list-marker": text,
      ...size ? { "data-list-marker-picture": "" } : {}
    },
    css: `${markerDecorationCss(decoration, body - (anchor - width * factor - lead + width))}${!node.childCount && mark2.fontSize !== void 0 ? "font-size:var(--dve-marker-size);" : ""}${size && url ? `--dve-marker-image:url("${url.replace(/"/g, "%22")}");--dve-marker-pic-w:${size.widthPt * 4 / 3}px;--dve-marker-pic-h:${size.heightPt * 4 / 3}px;` : ""}position:relative;text-indent:${body - indent}px;--dve-marker-left:${anchor - width * factor - lead - indent}px;--dve-marker-family:${cssFontStack(font.family)};--dve-marker-size:${font.sizePx}px;--dve-marker-weight:${font.bold ? "bold" : "normal"};--dve-marker-style:${font.italic ? "italic" : "normal"};--dve-marker-color:${safeColor}`
  };
}
function markerDecorationCss(decoration, gapPx) {
  let lines = [
    decoration.underline && "underline",
    (decoration.strike || decoration.doubleStrike) && "line-through"
  ].filter(Boolean), highlight = decoration.highlight ? wordHighlightColors[decoration.highlight] : void 0, double = decoration.doubleStrike && !decoration.strike && !decoration.underline;
  return `${lines.length ? `--dve-marker-lines:${lines.join(" ")};` : ""}${double ? "--dve-marker-line-style:double;" : ""}${decoration.caps ? "--dve-marker-case:uppercase;" : ""}${highlight ? `--dve-marker-highlight:${highlight};--dve-marker-pad:${Math.max(0, gapPx)}px;` : ""}`;
}

// src/docx/paragraph-style-attrs.ts
var REACH_BEFORE = 2, REACH_AFTER = 1;
function firstFrom(entries, pos) {
  let low = 0, high = entries.length;
  for (; low < high; ) {
    let middle = low + high >> 1;
    entries[middle].pos < pos ? low = middle + 1 : high = middle;
  }
  return low;
}
function neighbourDisplay(entries, from, to) {
  let start2 = Math.max(0, from - REACH_BEFORE), end3 = Math.min(entries.length, to + REACH_AFTER), slice = entries.slice(start2, end3), adjacent = (index) => {
    let entry = entries[index], next = entries[index + 1];
    return !!(entry && next && entry.pos + entry.node.nodeSize === next.pos);
  }, spaced = (index) => {
    let entry = entries[index];
    return entry && { ...entry.effective, styleId: entry.styleId };
  }, contextuals = slice.map(({ effective, styleId }, offset) => {
    let index = start2 + offset;
    return contextualSpacingTwips(
      adjacent(index - 1) ? spaced(index - 1) : void 0,
      { ...effective, styleId },
      adjacent(index) ? spaced(index + 1) : void 0
    );
  }), groups = paragraphBoxGroups(
    slice.map(({ effective, label }, offset) => ({
      formatting: effective,
      label,
      contextual: contextuals[offset],
      adjacentToNext: adjacent(start2 + offset)
    }))
  );
  return Array.from({ length: to - from }, (_, offset) => {
    let group = groups[from - start2 + offset];
    return { contextual: { ...contextuals[from - start2 + offset], ...group?.spacing }, group };
  });
}
function paragraphDecorationAttrs(node, projected, display) {
  let { effective, label, contextual, box, model, mode } = display, paragraph2 = projected.value, reset = mode === "original" && node.attrs.formatRevision && !projected.error ? `${ORIGINAL_PARAGRAPH_RESET};` : "", marker2 = listMarkerDisplay(
    node,
    { ...paragraph2, ...effective },
    label,
    model,
    display.measurer,
    display.pictureUrl
  ), list = label ? {
    listIndentLeftTwips: label.indentLeftTwips ?? null,
    listHangingTwips: label.hangingTwips ?? null,
    listFirstLineTwips: label.firstLineTwips ?? null
  } : { listIndentLeftTwips: null, listHangingTwips: null, listFirstLineTwips: null }, spacing = {
    ...contextual.beforeTwips !== void 0 ? { spacingBeforeTwips: contextual.beforeTwips } : {},
    ...contextual.afterTwips !== void 0 ? { spacingAfterTwips: contextual.afterTwips } : {}
  };
  return {
    style: `${reset}${paragraphStyle({
      ...withParagraphThemeColors(effective, model.theme),
      ...spacing,
      ...list,
      ...box ? { borderGroup: box } : {}
    })};${marker2.css}`,
    ...projected.error ? { "data-review-format-error": projected.error } : {},
    ...marker2.attributes,
    ...label || node.attrs.listLabelText != null ? {
      "data-list-label": label ? `${displayListLabel(label.text, label.markerFormat?.fontFamily)}${label.suffix === "space" ? " " : label.suffix === "none" ? "" : "	"}` : ""
    } : {},
    ...effective.direction || reset ? { dir: effective.direction ?? "ltr" } : {}
  };
}

// src/docx/paragraph-style-pass.ts
var idOf = (node) => String(node.attrs.id), sameLabel = (a, b) => a === b || JSON.stringify(a) === JSON.stringify(b), ParagraphStyleRenderer = class {
  /** Paragraphs whose display reads their content: a list label (its first run) or a section break. */
  contentSensitive = /* @__PURE__ */ new WeakSet();
  #projections = new AttributeCache();
  #attributes = new AttributeCache();
  #formatting = new AttributeCache();
  #state;
  project(node, mode) {
    return this.#projections.resolve(node.attrs, [mode], () => displayParagraph(node, mode));
  }
  clear() {
    this.#state = void 0;
  }
  /** The list labels of `doc`; section breaks, whose runs the lists read, show their content. */
  #labels(doc, inputs) {
    return documentListLabels(
      doc,
      inputs,
      (node) => this.project(node, inputs.mode).value,
      (node) => this.contentSensitive.add(node)
    );
  }
  #entry(node, pos, tableParagraph, inputs) {
    let { model, mode } = inputs, catalog = model.paragraphStyles, effective = this.#formatting.resolve(
      node.attrs,
      [
        catalog,
        JSON.stringify(tableParagraph),
        overridesTableStyleFontSizeAndJustification(model),
        mode
      ],
      () => {
        let paragraph2 = this.project(node, mode).value;
        return catalog || tableParagraph ? resolveParagraphFormatting(
          paragraph2,
          catalog,
          tableParagraph,
          overridesTableStyleFontSizeAndJustification(model)
        ) : paragraph2;
      }
    ), styleId = contextualStyleId(this.project(node, mode).value, catalog);
    return { node, pos, tableParagraph, effective, styleId, label: void 0, rendered: void 0 };
  }
  #entries(doc, inputs, from, to) {
    let entries = [];
    return visitStyledParagraphs(
      doc,
      inputs.model,
      (node, pos, tableStyle) => entries.push(this.#entry(node, pos, tableStyle?.paragraph, inputs)),
      from,
      to
    ), entries;
  }
  /**
   * The display attributes of entries `from` to `to`, reading their neighbours: contextual
   * spacing compares a paragraph with its adjacent siblings, and a border group's box with the
   * paragraphs on both sides and the spacing of the next.
   */
  #render(entries, from, to, inputs) {
    let { model, mode } = inputs, neighbours = neighbourDisplay(entries, from, to), rendered = [];
    for (let index = from; index < to; index++) {
      let { node, tableParagraph, effective, label } = entries[index], { contextual, group } = neighbours[index - from];
      (label || node.attrs.listLabelText != null) && this.contentSensitive.add(node);
      let dependencies = [
        model.paragraphStyles,
        JSON.stringify(tableParagraph),
        overridesTableStyleFontSizeAndJustification(model),
        model.characterStyles,
        model.theme,
        mode,
        inputs.measurer,
        JSON.stringify(label),
        inputs.pictureUrl,
        label ? node.firstChild : void 0,
        contextual.beforeTwips,
        contextual.afterTwips,
        group && JSON.stringify(group.box)
      ];
      rendered.push(
        this.#attributes.resolve(
          node.attrs,
          dependencies,
          () => paragraphDecorationAttrs(node, this.project(node, mode), {
            effective,
            label,
            contextual,
            box: group?.box,
            model,
            mode,
            measurer: inputs.measurer,
            pictureUrl: inputs.pictureUrl
          })
        )
      );
    }
    return rendered;
  }
  /** Every paragraph's decoration, from nothing but the caches. */
  full(doc, inputs) {
    this.contentSensitive = /* @__PURE__ */ new WeakSet();
    let labels2 = this.#labels(doc, inputs), entries = this.#entries(doc, inputs);
    for (let entry of entries) entry.label = labels2.get(idOf(entry.node));
    let rendered = this.#render(entries, 0, entries.length, inputs), decorations2 = entries.map((entry, index) => (entry.rendered = rendered[index], Decoration.node(entry.pos, entry.pos + entry.node.nodeSize, entry.rendered)));
    return this.#state = {
      doc,
      entries,
      labels: labels2,
      set: withChildLookup(createDecorationSet(doc, decorations2))
    }, this.#state;
  }
  /**
   * The pass of `previous` with text typed, deleted or pasted inside one paragraph whose display
   * does not read its content: no paragraph's display changes, so the set is only mapped.
   */
  typed(previous, edit, doc) {
    if (this.#state?.doc !== previous || edit.before.type.name !== "paragraph" || this.contentSensitive.has(edit.before))
      return;
    let { entries } = this.#state, index = firstFrom(entries, edit.pos), entry = entries[index];
    if (entry?.pos !== edit.pos || entry.node !== edit.before) return;
    entry.node = edit.after;
    let delta = edit.after.nodeSize - edit.before.nodeSize;
    for (let next = index + 1; next < entries.length; next++) entries[next].pos += delta;
    let set = withChildLookup(this.#state.set.map(edit.map, doc));
    return this.#state = { ...this.#state, doc, set }, this.#state;
  }
  /**
   * The pass of `previous` after an edit that replaced a few top-level blocks, or `undefined`
   * when the edit reached too much of the document for that to be quicker than a full pass.
   */
  update(previous, doc, inputs) {
    let state = this.#state;
    if (state?.doc !== previous) return;
    let range = blockRangeEdit(state.doc, doc, incrementalBlockLimit(doc));
    if (!range) return;
    let { entries } = state, low = firstFrom(entries, range.from), high = firstFrom(entries, range.toBefore), fresh = this.#entries(doc, inputs, range.fromIndex, range.toIndexAfter), removed = entries.splice(low, high - low, ...fresh), delta = range.toAfter - range.toBefore, freshEnd = low + fresh.length;
    for (let index = freshEnd; index < entries.length; index++) entries[index].pos += delta;
    let oldPos = (index) => entries[index].pos - (index >= freshEnd ? delta : 0), { labels: labels2 } = state, dirty = [], counts = (entry) => movesListCounter(entry.node, this.project(entry.node, inputs.mode).value, labels2, inputs);
    if (removed.some(counts) || fresh.some(counts))
      labels2 = this.#labels(doc, inputs), entries.forEach((entry, index) => {
        let label = labels2.get(idOf(entry.node));
        (index < low || index >= freshEnd) && !sameLabel(label, entry.label) && dirty.push(index), entry.label = label;
      });
    else for (let entry of fresh) entry.label = labels2.get(idOf(entry.node));
    let spans = [], reach = (from, to) => {
      let start2 = Math.max(0, from - REACH_BEFORE), end3 = Math.min(entries.length, to + REACH_AFTER), last = spans.at(-1);
      last && start2 <= last[1] ? last[1] = Math.max(last[1], end3) : spans.push([start2, end3]);
    };
    for (let index of dirty.filter((index2) => index2 < low)) reach(index, index + 1);
    reach(low, freshEnd);
    for (let index of dirty.filter((index2) => index2 >= freshEnd)) reach(index, index + 1);
    if (spans.reduce((sum, [from, to]) => sum + to - from, 0) > Math.max(64, entries.length / 3)) return;
    let stale = state.set.find(range.from, range.toBefore).filter((decoration) => decoration.from >= range.from && decoration.to <= range.toBefore), added = [];
    for (let [from, to] of spans)
      this.#render(entries, from, to, inputs).forEach((attrs, offset) => {
        let index = from + offset, entry = entries[index], isFresh = index >= low && index < freshEnd;
        if (!(!isFresh && attrs === entry.rendered)) {
          if (!isFresh) {
            let start2 = oldPos(index), end3 = start2 + entry.node.nodeSize;
            stale.push(
              ...state.set.find(start2, end3).filter((decoration) => decoration.from === start2 && decoration.to === end3)
            );
          }
          entry.rendered = attrs, added.push(Decoration.node(entry.pos, entry.pos + entry.node.nodeSize, attrs));
        }
      });
    let set = withChildLookup(
      removeDecorations(state.set, stale).map(range.map, doc).add(doc, added)
    );
    return this.#state = { doc, entries, labels: labels2, set }, this.#state;
  }
};
var SAMPLE = "AaBbCc", HEX = /^#[0-9a-f]{6}$/i, HIDDEN_FROM_GALLERY = /^(toc\s*\d|table of|footnote|endnote|header|footer|hyperlink|followed|index|caption|annotation|balloon|line number|page number|plain table|table grid)/i;
function recommendedStyles(all) {
  return all.filter((style, index) => index === 0 || !HIDDEN_FROM_GALLERY.test(style.name));
}
var HIDDEN_CHARACTER = /(char$|reference$|default paragraph font|hyperlink|page number|line number|placeholder)/i;
function recommendedCharacterStyles(all) {
  return all.filter((style) => !HIDDEN_CHARACTER.test(style.name));
}
function previewStyle(element, id, model, kind) {
  let run = resolveRunFormatting(
    { text: SAMPLE, ...kind === "character" && id ? { style: id } : {} },
    {
      ...kind === "paragraph" && id ? { paragraphStyleId: id } : {},
      paragraphCatalog: model.paragraphStyles,
      runCatalog: model.characterStyles
    }
  );
  run.fontFamily && (element.style.fontFamily = run.fontFamily), run.fontSize && (element.style.fontSize = `${Math.min(20, Math.max(11, run.fontSize * 1.2))}px`), run.bold && (element.style.fontWeight = "700"), run.italic && (element.style.fontStyle = "italic"), run.underline && (element.style.textDecoration = "underline"), run.color && HEX.test(run.color) && (element.style.color = run.color);
}
var displayStyleName = (name) => name && name.charAt(0).toUpperCase() + name.slice(1);
function createStyleTile(style, model, kind, choose) {
  let tile = document.createElement("button");
  tile.type = "button", tile.className = "style-tile", tile.dataset.styleId = style.id, tile.dataset.styleKind = kind;
  let displayName = style.label ?? displayStyleName(style.name);
  tile.setAttribute("aria-label", displayName), tile.title = displayName, tile.addEventListener("mousedown", (event) => event.preventDefault()), tile.addEventListener("click", () => choose(style.id));
  let sample = document.createElement("span");
  sample.className = "style-sample", sample.dataset.sample = SAMPLE, sample.setAttribute("aria-hidden", "true"), previewStyle(sample, style.id, model, kind);
  let name = document.createElement("span");
  return name.className = "style-name", name.textContent = displayName, tile.append(sample, name), tile;
}
function markSelectedTiles(root, selected, disabled) {
  for (let tile of root.querySelectorAll(".style-tile"))
    tile.setAttribute("aria-pressed", String(tile.dataset.styleId === selected)), tile.disabled = disabled;
}
var galleryCatalogs = /* @__PURE__ */ new WeakMap();
function syncStyleGallery(gallery, styles, selected, model, choose, disabled) {
  let key3 = JSON.stringify(styles), previous = galleryCatalogs.get(gallery);
  (gallery.dataset.key !== key3 || previous?.paragraphStyles !== model.paragraphStyles || previous?.characterStyles !== model.characterStyles) && (gallery.dataset.key = key3, galleryCatalogs.set(gallery, model), gallery.replaceChildren(
    ...styles.map((style) => createStyleTile(style, model, "paragraph", choose))
  )), markSelectedTiles(gallery, selected, disabled), gallery.querySelector('[aria-pressed="true"]')?.scrollIntoView?.({ block: "nearest", inline: "nearest" });
}

// src/docx/styles-pane.ts
function createStylesPane(onClose) {
  let element = document.createElement("aside");
  element.className = "dve-styles-pane", element.setAttribute("role", "complementary"), element.hidden = true;
  let latest, key3 = "", locale = "en", create = dialogButton("Create a Style"), modify = dialogButton("Modify Style");
  create.addEventListener("click", () => latest?.author(false)), modify.addEventListener("click", () => latest?.author(true));
  let actions = document.createElement("div");
  actions.className = "dve-styles-pane-actions", actions.append(create, modify);
  let close2 = () => {
    element.hidden = true, onClose();
  };
  return element.addEventListener("keydown", (event) => {
    event.key === "Escape" && close2();
  }), {
    element,
    get isOpen() {
      return !element.hidden;
    },
    open() {
      element.hidden = false, element.querySelector('[aria-pressed="true"], button')?.focus();
    },
    close: close2,
    render(data, next) {
      if (element.hidden) return;
      locale = next;
      let catalogsChanged = latest?.model.paragraphStyles !== data.model.paragraphStyles || latest?.model.characterStyles !== data.model.characterStyles;
      latest = data;
      let signature = JSON.stringify([
        data.allParagraph,
        data.allCharacter,
        next,
        data.selectedParagraph,
        data.selectedCharacter,
        data.disabled,
        data.canAuthor,
        data.canModify
      ]), listsChanged = signature !== key3 || catalogsChanged;
      if (key3 = signature, listsChanged) {
        let header = document.createElement("div");
        header.className = "dve-styles-pane-header";
        let title = document.createElement("h2");
        title.textContent = translate(locale, "Styles");
        let closeButton = document.createElement("button");
        closeButton.type = "button", closeButton.textContent = "\xD7", closeButton.setAttribute("aria-label", translate(locale, "Close")), closeButton.addEventListener("click", close2), header.append(title, closeButton);
        let list = (heading2, styles, kind) => {
          let wrap = document.createElement("div"), label = document.createElement("h3");
          label.textContent = heading2;
          let items = document.createElement("div");
          return items.className = "dve-styles-pane-list", items.append(
            ...styles.map(
              (style) => createStyleTile(
                style,
                data.model,
                kind,
                kind === "paragraph" ? data.chooseParagraph : data.chooseCharacter
              )
            )
          ), markSelectedTiles(
            items,
            kind === "paragraph" ? data.selectedParagraph : data.selectedCharacter,
            data.disabled
          ), wrap.append(label, items), wrap;
        };
        create.disabled = !data.canAuthor, modify.disabled = !data.canAuthor || !data.canModify, element.replaceChildren(
          header,
          actions,
          list(translate(locale, "Paragraph styles"), data.allParagraph, "paragraph"),
          ...data.allCharacter.length ? [
            list(
              translate(locale, "Character styles"),
              [{ id: "", name: translate(locale, "No character style") }, ...data.allCharacter],
              "character"
            )
          ] : []
        ), localizeElement(element, locale);
      }
    }
  };
}

// src/docx/styles-popover.ts
function section(title, tiles) {
  let wrap = document.createElement("div");
  wrap.className = "styles-section";
  let heading2 = document.createElement("div");
  heading2.className = "styles-section-title", heading2.textContent = title;
  let grid = document.createElement("div");
  return grid.className = "styles-grid", grid.append(...tiles), wrap.append(heading2, grid), wrap;
}
function commandButton(label, icon2, run) {
  let button2 = document.createElement("button");
  button2.type = "button", button2.className = "styles-command", button2.append(ribbonIcon(icon2, 16));
  let text = document.createElement("span");
  return text.textContent = label, button2.append(text), button2.addEventListener("mousedown", (event) => event.preventDefault()), button2.addEventListener("click", run), button2;
}
function openStylesGallery(anchor, data, onClose) {
  let locale = localeOf(anchor), pop = document.createElement("div");
  pop.className = "ribbon-popover styles-popover", pop.setAttribute("role", "dialog"), pop.setAttribute("aria-label", translate(locale, "Styles"));
  let finish = (run) => () => {
    run(), onClose();
  };
  pop.append(
    section(
      translate(locale, "Paragraph styles"),
      data.paragraph.map(
        (style) => createStyleTile(
          style,
          data.model,
          "paragraph",
          finish(() => data.chooseParagraph(style.id))
        )
      )
    )
  ), data.character.length && pop.append(
    section(
      translate(locale, "Character styles"),
      [{ id: "", name: translate(locale, "No character style") }, ...data.character].map(
        (style) => createStyleTile(
          style,
          data.model,
          "character",
          finish(() => data.chooseCharacter(style.id))
        )
      )
    )
  );
  let author = (modify2) => () => {
    onClose(), anchor.focus(), data.author(modify2);
  }, create = commandButton(translate(locale, "Create a Style"), "stylesPane", author(false)), modify = commandButton(translate(locale, "Modify Style"), "stylesPane", author(true));
  create.disabled = !data.canAuthor, modify.disabled = !data.canAuthor || !data.canModify;
  let commands = document.createElement("div");
  commands.className = "styles-commands";
  let clear = commandButton(
    translate(locale, "Clear formatting"),
    "clear",
    finish(() => data.clearFormatting())
  );
  clear.disabled = data.disabled, commands.append(
    create,
    modify,
    clear,
    commandButton(
      translate(locale, "Styles pane"),
      "stylesPane",
      finish(() => data.openPane())
    )
  ), pop.append(commands);
  for (let grid of pop.querySelectorAll(".styles-grid")) {
    let kind = grid.querySelector(".style-tile")?.dataset.styleKind;
    markSelectedTiles(
      grid,
      kind === "character" ? data.selectedCharacter : data.selectedParagraph,
      data.disabled
    );
  }
  mountPopover(anchor, pop, anchor, "end"), pop.querySelector('[aria-pressed="true"]')?.focus({ preventScroll: true });
}

// src/docx/styles-group.ts
var openDialogs = /* @__PURE__ */ new WeakMap(), styleGroups = /* @__PURE__ */ new WeakMap(), TILE_STEP = 170;
function stripButton(label, icon2) {
  let button2 = document.createElement("button");
  return button2.type = "button", button2.className = "style-strip-button", button2.setAttribute("aria-label", label), button2.title = label, button2.append(ribbonIcon(icon2, 12)), button2.addEventListener("mousedown", (event) => event.preventDefault()), button2;
}
function build(toolbar, latest) {
  let { locale } = latest, group = document.createElement("div");
  group.className = "ribbon-group", group.dataset.label = "Styles", group.dataset.caption = translate(locale, "Styles"), group.dataset.stylesGroup = "", group.setAttribute("role", "group"), group.setAttribute(
    "aria-label",
    translateTemplate(locale, "ribbon.groupControls", { group: group.dataset.caption })
  );
  let gallery = document.createElement("div");
  gallery.className = "ribbon-gallery", gallery.setAttribute("role", "group"), gallery.dataset.styleGallery = "", gallery.addEventListener(
    "wheel",
    (event) => {
      Math.abs(event.deltaY) <= Math.abs(event.deltaX) || (gallery.scrollLeft += event.deltaY, event.preventDefault());
    },
    { passive: false }
  );
  let previous = stripButton(translate(locale, "Previous styles"), "chevronLeft"), next = stripButton(translate(locale, "Next styles"), "chevronRight"), more = stripButton(translate(locale, "More styles"), "stylesMoreArrow");
  previous.addEventListener(
    "click",
    () => gallery.scrollBy({ left: -TILE_STEP, behavior: "smooth" })
  ), next.addEventListener("click", () => gallery.scrollBy({ left: TILE_STEP, behavior: "smooth" }));
  let strip = document.createElement("div");
  strip.className = "style-strip", strip.append(previous, next, more);
  let state = document.createElement("div");
  state.hidden = true, state.dataset.styleState = "";
  let select = document.createElement("select");
  select.dataset.paragraphStyles = "", state.append(select);
  let pane = createStylesPane(() => paneLauncher.ariaPressed = "false"), paneLauncher = launcher(translate(locale, "Styles pane"), { type: "search" });
  paneLauncher.removeAttribute("data-action"), paneLauncher.setAttribute("aria-pressed", "false");
  let showPane = () => {
    pane.open(), paneLauncher.setAttribute("aria-pressed", "true"), render();
  };
  paneLauncher.addEventListener("click", () => {
    pane.isOpen ? pane.close() : showPane();
  }), toolbar.parentElement?.querySelector(".dve-body")?.append(pane.element), group.append(row$1(gallery, strip), state, paneLauncher);
  let apply = (value) => {
    let { view, model } = latest;
    if (!view.editable) return;
    let catalogs = value ? stylesForApply(styleCatalogsOf(model), model.latentStyles, value, model.numberingCatalog) : void 0;
    if (value && !model.paragraphStyles?.styles[value] && !catalogs) return;
    let tr = view.state.tr;
    catalogs && (tr = tr.setDocAttribute("styleCatalogs", catalogs)), view.state.doc.nodesBetween(view.state.selection.from, view.state.selection.to, (node, pos) => {
      node.type.name === "paragraph" && (tr = tr.setNodeAttribute(pos, "style", value));
    }), tr.docChanged && view.dispatch(tr), view.focus();
  };
  select.addEventListener("change", () => apply(select.value)), gallery.addEventListener(
    "dve-choose-style",
    (event) => apply(event.detail)
  );
  let data = () => currentData(group, latest, apply, { select, pane, showPane });
  function render() {
    pane.render(data(), latest.locale);
  }
  return more.addEventListener("click", () => {
    if (more.getAttribute("aria-expanded") === "true") return closeRibbonPopover();
    openStylesGallery(more, data(), closeRibbonPopover);
  }), { group, select, gallery, pane, latest, render };
}
function currentData(group, latest, applyParagraph, controls) {
  let { view, model, locale } = latest, definitions = allowedParagraphStyles(model), normal = definitions.find((style) => style.isDefault), author = (modify) => {
    if (!latest.canAuthor || !latest.view.editable || openDialogs.get(group)?.isConnected) return;
    let { model: model2, view: view2, locale: locale2 } = latest, dialog = createStyleDialog({
      model: model2,
      locale: locale2,
      modify,
      selection: selectionStyle(view2, model2),
      submit: (edit) => latest.view === view2 && latest.canAuthor && commitStyleEdit(view2, latest.model, edit)
    }), host = controls.pane.element.parentElement ?? group;
    openDialogs.set(group, dialog.element), host.append(dialog.element), dialog.open();
  }, latent = latentStyleChoices(model, model.latentStyles), offered = [...definitions, ...latent.filter((style) => style.kind === "paragraph")], all = [
    defaultEntry(normal, locale),
    ...listedStyles(offered.filter((style) => !style.isDefault)).map(galleryEntry(locale))
  ], characterDefinitions = listedStyles([
    ...allowedCharacterStyles(model),
    ...latent.filter((style) => style.kind === "character")
  ]), characters = characterDefinitions.map(galleryEntry(locale));
  return {
    paragraph: galleryStyles(all, offered),
    character: galleryCharacterStyles(characterDefinitions, definitions, locale),
    allParagraph: all,
    allCharacter: characters,
    selectedParagraph: String(view.state.selection.$from.parent.attrs.style ?? ""),
    selectedCharacter: characterStyleAtSelection(view),
    model: withLatentStyles(model, latent),
    disabled: controls.select.disabled,
    canAuthor: latest.canAuthor && view.editable,
    canModify: definitions.length > 0 || characters.length > 0 || Object.keys(model.tableStyles?.styles ?? {}).length > 0,
    author,
    chooseParagraph: applyParagraph,
    chooseCharacter: (value) => emit(group, "ribbon-action", { type: "characterStyle", value }),
    clearFormatting: () => emit(group, "ribbon-action", { type: "clear" }),
    openPane: controls.showPane
  };
}
function syncStylePicker(toolbar, view, model, locale, canAuthor = view.editable && !model.protection?.enforced) {
  let latest = { view, model, locale, canAuthor }, controls = styleGroups.get(toolbar);
  if (!controls) {
    controls = build(toolbar, latest), styleGroups.set(toolbar, controls);
    let home = toolbar.querySelector("#dve-panel-home");
    home?.insertBefore(controls.group, home.querySelector('.ribbon-group[data-label="Editing"]')), controls.select.setAttribute("aria-label", translate(locale, "styles.label")), reapplyRibbonVisibility(toolbar);
  }
  Object.assign(controls.latest, latest);
  let { select, gallery, render } = controls;
  select.setAttribute("aria-label", translate(locale, "styles.label"));
  let definitions = allowedParagraphStyles(model), selected = String(view.state.selection.$from.parent.attrs.style ?? ""), latent = latentStyleChoices(model, model.latentStyles).filter(
    (style) => style.kind === "paragraph"
  ), options = [
    { id: "", name: translate(locale, "styles.inherit") },
    ...listedStyles([...definitions, ...latent]).map(galleryEntry(locale))
  ];
  if (selected && !options.some((style) => style.id === selected)) {
    let style = model.paragraphStyles?.styles[selected];
    options.push(style ? galleryEntry(locale)(style) : { id: selected, name: selected });
  }
  select.replaceChildren(
    ...options.map((style) => new Option(style.label ?? style.name, style.id))
  ), select.value = selected, select.disabled = !view.editable || !definitions.length;
  let normal = definitions.find((style) => style.isDefault), offered = [...definitions, ...latent], tiles = galleryStyles(
    [
      defaultEntry(normal, locale),
      ...listedStyles(offered.filter((style) => !style.isDefault)).map(galleryEntry(locale))
    ],
    offered
  );
  syncStyleGallery(
    gallery,
    tiles,
    selected,
    withLatentStyles(model, latentStyleChoices(model, model.latentStyles)),
    (id) => {
      select.value = id, gallery.dispatchEvent(new CustomEvent("dve-choose-style", { detail: id }));
    },
    select.disabled
  ), render();
}
function resetStylePicker(toolbar) {
  if (!toolbar) return;
  let controls = styleGroups.get(toolbar);
  controls && (styleGroups.delete(toolbar), openDialogs.get(controls.group)?.remove(), controls.pane.element.remove(), controls.group.remove());
}
var galleryEntry = (locale) => (style) => {
  let name = styleDisplayName(style), label = localizedStyleName(style, locale);
  return label === name ? { id: style.id, name } : { id: style.id, name, label };
}, defaultEntry = (normal, locale) => normal?.name ? { ...galleryEntry(locale)(normal), id: "", name: normal.name } : { id: "", name: translate(locale, "styles.inherit") }, marksGallery = (definitions) => definitions.some((style) => style.quickFormat !== void 0);
function galleryStyles(all, definitions) {
  if (!marksGallery(definitions)) return recommendedStyles(all);
  let byId = new Map(definitions.map((style) => [style.id, style]));
  return all.filter((entry, index) => {
    let style = byId.get(entry.id);
    return index === 0 || style !== void 0 && isGalleryStyle(style, true);
  });
}
function galleryCharacterStyles(characters, paragraphs, locale) {
  let entry = galleryEntry(locale);
  return marksGallery([...paragraphs, ...characters]) ? characters.filter((style) => isGalleryStyle(style, true)).map(entry) : recommendedCharacterStyles(characters.map(entry));
}
var previews = /* @__PURE__ */ new WeakMap();
function withLatentStyles(model, latent) {
  if (!latent.length) return model;
  let key3 = model.characterStyles ?? model, cached = previews.get(key3);
  if (cached && latent.every((style) => defines(cached, style.id))) return cached;
  let catalogs = styleCatalogsOf(model);
  for (let style of latent)
    catalogs = stylesForApply(catalogs, model.latentStyles, style.id) ?? catalogs;
  let preview = { ...model, ...catalogs };
  return previews.set(key3, preview), preview;
}
var defines = (model, id) => !!(model.paragraphStyles?.styles[id] ?? model.characterStyles?.styles[id]);

// src/docx/paragraph-styles.ts
function paragraphStylesPlugin(getModel, getMode = () => "all", pictureUrl2) {
  let measurer = scaleMeasurer(), cache = new DecorationCache(), renderer = new ParagraphStyleRenderer();
  return new Plugin({
    view(view) {
      let reload = () => {
        measurer = scaleMeasurer(), cache.clear(), renderer.clear(), view.dispatch(
          view.state.tr.setMeta("list-marker-fonts", true).setMeta("addToHistory", false)
        );
      }, stop = onFontSetChange(document.fonts, reload), catalog, destroyed = false, prepare = () => {
        let next = getModel().numberingCatalog;
        next !== catalog && (catalog = next, prepareListNumberFormats(next)?.then(
          () => !destroyed && reload(),
          () => {
          }
        ));
      };
      return prepare(), {
        update: prepare,
        destroy: () => {
          destroyed = true, stop();
        }
      };
    },
    props: {
      decorations(state) {
        let model = getModel(), mode = getMode(), breaks = model.sections?.slice(0, -1).map((section3) => section3.endsAtBlockId), inputs = [
          model.paragraphStyles,
          model.tableStyles,
          overridesTableStyleFontSizeAndJustification(model),
          model.numberingCatalog,
          model.theme,
          model.characterStyles,
          JSON.stringify(breaks),
          model.latentStyles,
          model.usesImplicitNormalStyle,
          model.doNotUseHtmlParagraphAutoSpacing,
          mode
        ], cached = cache.get(state.doc, inputs);
        if (cached) return cached;
        let pass = { model, mode, sectionBreaks: new Set(breaks), measurer, pictureUrl: pictureUrl2 }, previous = cache.previous(inputs), edit = previous && textblockEdit(previous.doc, state.doc), next = previous && edit && renderer.typed(previous.doc, edit, state.doc) || previous && renderer.update(previous.doc, state.doc, pass) || renderer.full(state.doc, pass);
        return cache.set(state.doc, inputs, next.set);
      }
    }
  });
}
var changeMark = (node) => node.marks.find((mark2) => mark2.type.name === "insertion" || mark2.type.name === "deletion");
function markNode(node, pos, context, marks3) {
  let { mode, markup } = context, end3 = pos + node.nodeSize, formatting = mode === "all" && markup.formatting, shown = (author) => !markup.hiddenAuthors.includes(author ?? ""), paragraphRevision = paragraphFormattingRevision(node);
  formatting && paragraphRevision && shown(paragraphRevision.author) && marks3.push({ from: pos, to: end3, node: true, className: "dve-revision-format-markup" });
  let rowRevision = rowRevisionOf(node);
  rowRevision && isRunHiddenForReview({ text: "", revision: rowRevision }, mode) && marks3.push({ from: pos, to: end3, node: true, className: "dve-revision-hidden" });
  let markRevision = node.type.name === "paragraph" ? paragraphMarkRevision(node) : void 0;
  if (markRevision && isParagraphMarkMergedForReview(markRevision, mode) && marks3.push({ from: pos, to: end3, node: true, className: "dve-mark-merged" }), mode === "all" && markRevision && shown(markRevision.author) && marks3.push({
    from: end3 - 1,
    to: end3 - 1,
    node: false,
    className: "",
    pilcrow: markRevision.kind
  }), mode === "all" && node.type.name === "paragraph") {
    let balloon = paragraphBalloons(node, context.model, markup);
    balloon.length && marks3.push({ from: pos + 1, to: pos + 1, node: false, className: "", balloon });
  }
  let tableText = mode === "all" && node.type.name === "table" ? tableBalloon(node, markup) : void 0;
  tableText && marks3.push({ from: pos, to: pos, node: false, className: "", balloon: [tableText] });
  let cellText = mode === "all" && node.type.name === "tableCell" ? cellBalloon(node, markup) : void 0;
  if (cellText && node.firstChild?.isTextblock && marks3.push({ from: pos + 2, to: pos + 2, node: false, className: "", balloon: [cellText] }), !node.isInline) return;
  let run = inlineNodeRun(node), formatRevision = formattingRevision(node) ?? (run?.formatRevision?.kind === "formatChange" ? run.formatRevision : void 0) ?? (run?.revision?.kind === "formatChange" ? run.revision : void 0);
  formatting && formatRevision && shown(formatRevision.author) && marks3.push({ from: pos, to: end3, node: false, className: "dve-revision-format-markup" });
  let change = mode === "all" ? changeMark(node) : void 0;
  change && !shown(String(change.attrs.author ?? "")) && marks3.push({
    from: pos,
    to: end3,
    node: false,
    className: change.type.name === "deletion" ? "dve-revision-hidden" : "dve-revision-unshown"
  }), run && isRunHiddenForReview(run, mode) && marks3.push({ from: pos, to: end3, node: false, className: "dve-revision-hidden" });
}
function markContent(parent, start2, context) {
  let marks3 = [];
  return parent.descendants((node, offset) => markNode(node, start2 + offset, context, marks3)), marks3;
}
var blockMarks = /* @__PURE__ */ new Map(), contextKey = ({ mode, markup }) => `${mode}|${markup.formatting}|${markup.hiddenAuthors.join("\0")}`;
function marksOfBlock(block, context) {
  let key3 = contextKey(context), blocks = blockMarks.get(key3);
  blocks || blockMarks.set(key3, blocks = /* @__PURE__ */ new WeakMap());
  let marks3 = blocks.get(block);
  return marks3 || (marks3 = [], markNode(block, 0, context, marks3), marks3.push(...markContent(block, 1, context)), blocks.set(block, marks3)), marks3;
}
function pilcrowElement(kind) {
  let mark2 = document.createElement("span");
  return mark2.className = "dve-revision-pilcrow", addRevisionClasses(mark2, kind), mark2.contentEditable = "false", mark2.setAttribute("aria-hidden", "true"), mark2.textContent = "\xB6", mark2;
}
function place2(marks3, offset, decorations2) {
  for (let { from, to, node, className, balloon, pilcrow } of marks3)
    decorations2.push(
      pilcrow ? Decoration.widget(from + offset, () => pilcrowElement(pilcrow), {
        side: 1,
        ignoreSelection: true,
        key: `pilcrow:${pilcrow}`
      }) : balloon ? Decoration.widget(from + offset, () => balloonElement(balloon), {
        side: -1,
        ignoreSelection: true,
        key: `balloon:${balloon.join("|")}`
      }) : (node ? Decoration.node : Decoration.inline)(from + offset, to + offset, {
        class: className
      })
    );
}
function reviewDisplayPlugin(getMode, getMarkup = () => DEFAULT_REVIEW_MARKUP, getModel = () => {
}) {
  let cachedDoc, cachedMode, cachedDecorations;
  return new Plugin({
    props: {
      attributes: () => ({
        "data-review-display": getMode(),
        ...getMarkup().formatting ? {} : { "data-review-formatting": "hidden" }
      }),
      decorations(state) {
        let context = { mode: getMode(), markup: getMarkup(), model: getModel() }, mode = contextKey(context);
        if (state.doc === cachedDoc && mode === cachedMode) return cachedDecorations;
        let decorations2 = [], edit = cachedDoc && mode === cachedMode ? textblockEdit(cachedDoc, state.doc) : null, range = !edit && cachedDoc && mode === cachedMode ? blockRangeEdit(cachedDoc, state.doc, incrementalBlockLimit(state.doc)) : null;
        if (edit) {
          let start2 = edit.pos + 1;
          place2(markContent(edit.after, start2, context), 0, decorations2);
          let previous = cachedDecorations ?? DecorationSet.empty, stale = decorationsWithin(previous, start2, edit.pos + edit.before.nodeSize - 1);
          cachedDecorations = previous.remove(stale).map(edit.map, state.doc).add(state.doc, decorations2);
        } else if (range) {
          let offset = range.from;
          for (let index = range.fromIndex; index < range.toIndexAfter; index++) {
            let block = state.doc.child(index);
            place2(marksOfBlock(block, context), offset, decorations2), offset += block.nodeSize;
          }
          let previous = cachedDecorations ?? DecorationSet.empty, stale = decorationsWithin(previous, range.from, range.toBefore), next = removeDecorations(previous, stale).map(range.map, state.doc).add(state.doc, decorations2);
          cachedDecorations = next === DecorationSet.empty ? null : next;
        } else
          state.doc.forEach(
            (block, offset) => place2(marksOfBlock(block, context), offset, decorations2)
          ), cachedDecorations = decorations2.length ? createDecorationSet(state.doc, decorations2) : null;
        return cachedDoc = state.doc, cachedMode = mode, cachedDecorations;
      }
    }
  });
}
var FORMAT_MARKS = [
  "bold",
  "italic",
  "underline",
  "strike",
  "highlight",
  "verticalAlign",
  "language",
  "runRtl",
  "font",
  "runProperties"
], NEUTRAL_FORMAT = "font:inherit;color:inherit;background-color:transparent;text-decoration:none;text-transform:none;font-variant-caps:normal;letter-spacing:normal;vertical-align:baseline;position:static;top:auto;opacity:1;font-kerning:auto";
function reviewRunMarksPlugin(getMode) {
  let refreshers = /* @__PURE__ */ new Set(), markViews = {};
  for (let name of FORMAT_MARKS)
    markViews[name] = (mark2, view, inline) => {
      let rendered = DOMSerializer.renderSpec(
        view.dom.ownerDocument,
        mark2.type.spec.toDOM(mark2, inline)
      ), dom = rendered.dom, originals = new Map(
        ["style", "class", "lang", "dir"].map((name2) => [name2, dom.getAttribute(name2)])
      ), refresh = () => {
        for (let [name2, value] of originals)
          value === null ? dom.removeAttribute(name2) : dom.setAttribute(name2, value);
        getMode() === "original" && (dom.style.cssText = NEUTRAL_FORMAT, dom.removeAttribute("lang"), dom.removeAttribute("dir"), dom.classList.remove("dve-hidden-text"));
      };
      return refreshers.add(refresh), refresh(), {
        dom,
        ...rendered.contentDOM ? { contentDOM: rendered.contentDOM } : {},
        ignoreMutation: (mutation) => mutation.type === "attributes" && mutation.target === dom,
        destroy: () => {
          refreshers.delete(refresh);
        }
      };
    };
  return new Plugin({
    props: { markViews },
    view() {
      let mode = getMode();
      return {
        update() {
          let next = getMode();
          if (next !== mode) {
            mode = next;
            for (let refresh of refreshers) refresh();
          }
        },
        destroy: () => refreshers.clear()
      };
    }
  });
}
var PastedWordNotes = class {
  constructor(doc, owner, model) {
    this.doc = doc;
    this.owner = owner;
    this.original = restoreNoteParts(doc.attrs.noteParts, model), this.model = { ...model, ...this.original };
  }
  doc;
  owner;
  model;
  original;
  staged = /* @__PURE__ */ new Map();
  get size() {
    return this.staged.size;
  }
  add(kind, normalizedHtml) {
    if (!normalizedHtml || this.staged.size >= 512) return;
    let template = this.owner.createElement("template");
    template.innerHTML = normalizedHtml;
    let parsed = DOMParser$1.fromSchema(this.doc.type.schema).parse(template.content), paragraphs = [];
    if (parsed.forEach((node) => {
      if (node.type.name !== "paragraph") return;
      let runs = [];
      node.forEach((child) => appendInlineNode(runs, child)), paragraphs.push(paragraphFromAttrs(node.attrs, "", runs));
    }), !paragraphs.length || paragraphs.length !== parsed.childCount) return;
    let { note, key: key3, format } = createNote(this.model, kind, paragraphs);
    if (Number.isSafeInteger(Number(note.id)))
      return this.model[key3] = [...this.model[key3] ?? [], note], this.staged.set(`${kind}:${note.id}`, { key: key3, note }), { id: note.id, format };
  }
  insertedParts(references, styles) {
    let parts = { ...this.original }, changed = false;
    for (let id of references) {
      let story = this.staged.get(id);
      if (story) {
        for (let block of story.note.blocks)
          if (block.type === "paragraph") {
            block.style && styles.add(block.style);
            for (let run of block.runs) run.style && styles.add(run.style);
          }
        parts[story.key] = [...parts[story.key] ?? [], story.note], changed = true;
      }
    }
    return changed ? notePartsJson(parts) : void 0;
  }
};

// src/docx/word-paste.ts
function wordHtmlForPaste(html, model, mode = "source", pictures, styles = new WordPasteStyles(styleCatalogsOf(model), false), notes) {
  return normalizeWordClipboardHtml(html, {
    mode,
    picture: (_source, index) => pictures?.[index],
    ...notes && { note: notes.add.bind(notes) },
    numId: (list) => {
      try {
        let created = createListDefinition(model.numberingCatalog, list.levels);
        return model.numberingCatalog = created.catalog, created.numId;
      } catch {
        return;
      }
    },
    paragraphStyleId: (name, css) => styles.resolve("paragraph", name, css),
    characterStyleId: (name, css) => styles.resolve("character", name, css)
  });
}
var wordPasteKey = new PluginKey("dveWordPaste");
function wordPastePlugin(model, mode = () => "source", pictures, allowDocumentParts = false) {
  let fromWord = false, pending;
  return new Plugin({
    key: wordPasteKey,
    appendTransaction(transactions, oldState, next) {
      let staged = pending;
      if (pending = void 0, !staged || staged.doc !== oldState.doc || model().protection?.enforced || oldState.doc.attrs.styleCatalogs !== next.doc.attrs.styleCatalogs || oldState.doc.attrs.noteParts !== next.doc.attrs.noteParts || !transactions.some((tr2) => tr2.docChanged && tr2.getMeta("uiEvent") === "paste"))
        return null;
      let used = /* @__PURE__ */ new Set(), references = /* @__PURE__ */ new Set(), from = oldState.selection.from, to = next.selection.to;
      if (from > to) return null;
      next.doc.nodesBetween(from, to, (node) => {
        node.type.name === "paragraph" && used.add(node.attrs.style), node.type.name === "noteReference" && references.add(`${node.attrs.kind}:${node.attrs.id}`);
        for (let mark2 of node.marks)
          mark2.type.name === "characterStyle" && used.add(mark2.attrs.id);
      });
      let parts = staged.notes.insertedParts(references, used), catalogs = staged.styles.insertedCatalogs(used), tr = next.tr;
      return parts && tr.setDocAttribute("noteParts", parts), catalogs && tr.setDocAttribute("styleCatalogs", catalogs), tr.docChanged ? tr : null;
    },
    props: {
      transformPastedHTML: (html, view) => {
        pending = void 0;
        let target = model(), allowParts = allowDocumentParts && !target.protection?.enforced, styles = new WordPasteStyles(styleCatalogsOf(target), allowParts), notes = allowParts ? new PastedWordNotes(view.state.doc, view.dom.ownerDocument, target) : void 0, normalized = wordHtmlForPaste(html, target, mode(), pictures?.(), styles, notes);
        return notes && (styles.created.size || notes.size) && (pending = { doc: view.state.doc, styles, notes }), fromWord = normalized !== null, normalized ?? html;
      },
      transformPasted: (slice, view) => {
        let word = fromWord;
        fromWord = false;
        let { $from, empty } = view.state.selection, first = slice.content.firstChild;
        return !word || !empty || slice.openStart === 0 || $from.parent.type.name !== "paragraph" || $from.parent.content.size !== 0 || first?.type.name !== "paragraph" ? slice : new Slice(slice.content, 0, slice.openEnd);
      }
    }
  });
}
function autoCorrectPlugin(getModel, getOptions) {
  return new Plugin({
    props: {
      handleTextInput(view, from, to, text) {
        if (!view.editable || text.length !== 1) return false;
        let { state } = view, $from = state.doc.resolve(from);
        if (!$from.parent.isTextblock || $from.parent.type.name !== "paragraph") return false;
        let before = $from.parent.textBetween(0, $from.parentOffset, "\0"), action = autoCorrectTextInput(before, text, getOptions?.());
        if (!action) return false;
        if (action.kind === "list") {
          if ($from.parent.attrs.numId != null || formattingLimited(state)) return false;
          view.dispatch(closeHistory(state.tr.insertText(text, from, to)));
          let nextState = view.state, paraPos = nextState.doc.resolve(from).before(nextState.doc.resolve(from).depth), para = nextState.doc.nodeAt(paraPos);
          if (!para) return true;
          let model = getModel(), created = ensureListDefinition(model.numberingCatalog, action.listKind);
          model.numberingCatalog = created.catalog;
          let tr = nextState.tr.delete(from - action.deleteBefore, from + text.length);
          return tr = tr.setNodeMarkup(paraPos, void 0, {
            ...para.attrs,
            numId: created.numId,
            ilvl: 0
          }), view.dispatch(closeHistory(tr.scrollIntoView())), true;
        }
        view.dispatch(closeHistory(state.tr.insertText(text, from, to)));
        let replaceFrom = from - action.deleteBefore, replaceTo = from + text.length;
        return view.dispatch(closeHistory(view.state.tr.insertText(action.text, replaceFrom, replaceTo))), true;
      }
    }
  });
}
var OPTIONS = [
  ["source", "Keep Source Formatting"],
  ["merge", "Merge Formatting"],
  ["text", "Keep Text Only"]
], shortcuts = { source: "K", merge: "M", text: "T" };
function pasteOptionItems(range, locale) {
  return OPTIONS.map(([id, label]) => ({
    id,
    label: translate(locale, label),
    shortcut: shortcuts[id],
    checked: range.option === id,
    disabled: id === "text" ? !range.payload.text : !range.payload.html
  }));
}
var PasteOptionsView = class {
  constructor(view, host) {
    this.view = view;
    this.host = host;
    view.dom.addEventListener("keydown", this.keydown), view.dom.addEventListener("keyup", this.keyup), window.addEventListener("scroll", this.reposition, true), window.addEventListener("resize", this.reposition);
  }
  view;
  host;
  button;
  menu;
  shown = null;
  frame = 0;
  ctrlAlone = false;
  reposition = () => this.place();
  keydown = (event) => {
    this.ctrlAlone = event.key === "Control" && !event.altKey && !event.shiftKey && !event.metaKey && !event.isComposing, event.key === "Escape" && this.shown && !this.menu && dismissPasteOptions(this.view) && event.preventDefault();
  };
  keyup = (event) => {
    event.key === "Control" && this.ctrlAlone && this.shown && this.openMenu(), this.ctrlAlone = false;
  };
  update() {
    let range = pastedRange(this.view);
    if (range === this.shown) return;
    if (this.shown = range, this.closeMenu(), !range) {
      this.button?.remove(), this.button = void 0;
      return;
    }
    let container = this.host.container();
    if (!container) return;
    if (!this.button) {
      let button2 = document.createElement("button");
      button2.type = "button", button2.className = "dve-paste-options", button2.setAttribute("aria-haspopup", "menu"), button2.append(ribbonIcon("paste", 16)), button2.addEventListener("mousedown", (event) => event.preventDefault()), button2.addEventListener("click", () => this.openMenu()), this.button = button2;
    }
    let label = translate(this.host.locale(), "Paste Options (Ctrl)");
    this.button.title = label, this.button.setAttribute("aria-label", label), container.append(this.button), this.place();
  }
  /** Puts the button just below and after the end of the pasted range, once layout settles
   * (the print layout redraws the visible caret, which the editor's own text follows, after a
   * transaction). */
  place() {
    cancelAnimationFrame(this.frame), this.frame = requestAnimationFrame(() => this.placeNow());
  }
  placeNow() {
    let range = this.shown, button2 = this.button;
    if (!(!range || !button2 || this.view.isDestroyed))
      try {
        let end3 = this.view.coordsAtPos(Math.min(range.to, this.view.state.doc.content.size));
        button2.style.left = `${Math.round(end3.right + 2)}px`, button2.style.top = `${Math.round(end3.bottom + 2)}px`;
      } catch {
      }
  }
  openMenu() {
    let range = this.shown, container = this.host.container();
    if (!range || !container || !this.button) return;
    this.closeMenu(), defineContextMenu();
    let rect = this.button.getBoundingClientRect(), locale = this.host.locale(), menu = document.createElement("office-ui-context-menu"), items = pasteOptionItems(range, locale);
    menu.state = {
      x: rect.left,
      y: rect.bottom,
      label: translate(locale, "Paste Options (Ctrl)"),
      items
    };
    let select = (id) => {
      menu !== this.menu || this.shown !== range || this.view.isDestroyed || !items.some((item) => item.id === id && !item.disabled) || (this.closeMenu(), applyPasteOption(this.view, id), this.view.focus());
    };
    menu.addEventListener(
      "keydown",
      (event) => {
        if (event.isComposing || event.altKey || event.ctrlKey || event.metaKey) return;
        let key3 = event.key.toUpperCase(), choice = OPTIONS.find(([id2]) => shortcuts[id2] === key3);
        if (!choice) return;
        event.preventDefault(), event.stopPropagation();
        let [id] = choice;
        select(id);
      },
      true
    ), menu.addEventListener("office-menu-request", (event) => {
      select(event.detail.id);
    }), menu.addEventListener("office-menu-close", () => {
      this.closeMenu(), this.view.focus();
    }), this.menu = menu, container.append(menu);
  }
  closeMenu() {
    this.menu?.remove(), this.menu = void 0;
  }
  destroy() {
    cancelAnimationFrame(this.frame), this.closeMenu(), this.button?.remove(), this.view.dom.removeEventListener("keydown", this.keydown), this.view.dom.removeEventListener("keyup", this.keyup), window.removeEventListener("scroll", this.reposition, true), window.removeEventListener("resize", this.reposition);
  }
};
function pasteOptionsButtonPlugin(host) {
  return new Plugin({ view: (view) => new PasteOptionsView(view, host) });
}
var PASTE_OFFSET = 12, placementOf = (node) => {
  try {
    return typeof node.attrs.placement == "string" ? JSON.parse(node.attrs.placement) : void 0;
  } catch {
    return;
  }
};
function floatingSpots(doc) {
  let spots = /* @__PURE__ */ new Set();
  return doc.descendants((node) => {
    if (node.type.name !== "image" || !node.attrs.anchored) return true;
    let placement = placementOf(node);
    return placement && spots.add(spotOf(placement)), false;
  }), spots;
}
var spotOf = (placement) => `${String(placement.offsetXPx)},${String(placement.offsetYPx)},${String(placement.relativeFrom)},${String(placement.relativeFromV)}`;
function offsetInk(fragment, taken) {
  let nodes = [];
  return fragment.forEach((node) => {
    if (node.type.name === "image" && node.attrs.ink && node.attrs.anchored) {
      let placement = placementOf(node);
      if (placement && taken.has(spotOf(placement)) && typeof placement.offsetXPx == "number") {
        let moved = {
          ...placement,
          offsetXPx: placement.offsetXPx + PASTE_OFFSET,
          offsetYPx: (typeof placement.offsetYPx == "number" ? placement.offsetYPx : 0) + PASTE_OFFSET
        };
        nodes.push(
          node.type.create({ ...node.attrs, placement: JSON.stringify(moved) }, null, node.marks)
        );
        return;
      }
    }
    nodes.push(node.isLeaf ? node : node.copy(offsetInk(node.content, taken)));
  }), Fragment.from(nodes);
}
function inkPastePlugin() {
  return new Plugin({
    props: {
      transformPasted(slice, view) {
        let ink = false;
        return slice.content.descendants((node) => (ink ||= !!node.attrs.ink, !ink)), ink ? new Slice(
          offsetInk(slice.content, floatingSpots(view.state.doc)),
          slice.openStart,
          slice.openEnd
        ) : slice;
      }
    },
    appendTransaction(transactions, _old, state) {
      let paste = transactions.find((tr) => tr.getMeta("uiEvent") === "paste" && tr.docChanged);
      if (!paste) return null;
      let end3 = state.selection.from, start2 = end3;
      paste.mapping.maps.forEach(
        (map) => map.forEach((_oldStart, _oldEnd, newStart) => {
          start2 = Math.min(start2, newStart);
        })
      );
      let last;
      return state.doc.nodesBetween(Math.max(0, start2), end3, (node, pos) => (node.type.name === "image" && node.attrs.ink && (last = pos), true)), last === void 0 ? null : state.tr.setSelection(NodeSelection.create(state.doc, last));
    }
  });
}
function resetClickCount(view, event) {
  let input = view.input;
  return event.detail === 1 && input?.lastClick && (input.lastClick = { time: 0, x: 0, y: 0, type: "", button: 0 }), false;
}
var browserClickCountPlugin = () => new Plugin({ props: { handleDOMEvents: { mousedown: resetClickCount } } });
function keepKeyboardCaret(view) {
  let input = view.input;
  return input?.lastFocus && (input.lastFocus = 0), false;
}
var keyboardCaretPlugin = () => new Plugin({ props: { handleDOMEvents: { keydown: keepKeyboardCaret } } });
var bookmarkMarksKey = new PluginKey("docx-bookmark-marks");
function mark(kind, name) {
  return () => {
    let span = document.createElement("span");
    return span.className = `dve-bookmark-mark dve-bookmark-${kind}`, span.dataset.bookmark = name, span.setAttribute("aria-hidden", "true"), span.contentEditable = "false", span;
  };
}
function marks2(doc) {
  let decorations2 = [];
  for (let { name, from, to } of bookmarkRanges(doc)) {
    if (name.startsWith("_")) continue;
    let options = { side: -1, ignoreSelection: true, key: `bookmark-${name}` };
    from === to ? decorations2.push(
      Decoration.widget(from, mark("point", name), { ...options, key: `${options.key}-point` })
    ) : decorations2.push(
      Decoration.widget(from, mark("start", name), { ...options, key: `${options.key}-start` }),
      Decoration.widget(to, mark("end", name), { ...options, key: `${options.key}-end` })
    );
  }
  return DecorationSet.create(doc, decorations2);
}
var changesBookmarks = (step) => step instanceof AttrStep && (step.attr === BOOKMARK_ANCHORS || step.attr === "bookmarks");
function bookmarkMarksPlugin() {
  return new Plugin({
    key: bookmarkMarksKey,
    state: {
      init: (_, state) => marks2(state.doc),
      apply(tr, set, _old, state) {
        return tr.docChanged ? tr.steps.some(changesBookmarks) ? marks2(state.doc) : set.map(tr.mapping, tr.doc) : set;
      }
    },
    props: { decorations: (state) => bookmarkMarksKey.getState(state) }
  });
}
var REASON = "Editing is restricted by document protection", TITLE = "data-protection-title", protectionPlugin = (host) => editRestrictionPlugin(
  () => host.model().protection,
  () => host.reviewAuthor?.() ?? "Author",
  () => styleLocks(host.model()),
  (view) => {
    import('./protection-notice-JNKPQUMW.js').then(
      (notice) => notice.showProtectionNotice(view, translate(host.locale(), REASON))
    );
  }
);
function syncProtectionControls(toolbar, protection, locale) {
  for (let control of toolbar.querySelectorAll(`[${TITLE}]`))
    control.title = control.getAttribute(TITLE) ?? "", control.removeAttribute(TITLE);
  let { controls, review } = restrictedControls(toolbar, protection);
  !controls.length && !review.length && toolbar.getRootNode().querySelector(".dve-protection-notice")?.remove();
  let commands = review.map((label) => findLocalizedControl(toolbar, label));
  for (let control of [...controls, ...commands])
    control && (control.disabled = true, control.hasAttribute(TITLE) || control.setAttribute(TITLE, control.title), control.title = translate(locale, REASON));
}

// src/docx/editor-plugins.ts
function pastePlugins(host) {
  let controller = new PasteController();
  return [
    wordPastePlugin(
      () => host.model(),
      () => controller.option === "merge" ? "merge" : "source",
      () => controller.payload?.pictures,
      !host.yjs
    ),
    pasteOptionsPlugin(controller),
    inkPastePlugin(),
    ...host.pasteOptions ? [pasteOptionsButtonPlugin(host.pasteOptions)] : [],
    keymap({ "Mod-Alt-v": () => (host.pasteSpecial?.(), !!host.pasteSpecial) })
  ];
}
function bodyPlugins(host) {
  return [
    ...host.yjs ? [] : [history()],
    // Comments are deleted with their text and copied with it, in the room's threads in Yjs.
    commentLifecyclePlugin(host.commentThreads),
    browserClickCountPlugin(),
    keyboardCaretPlugin(),
    ...host.extraPlugins,
    ...pastePlugins(host),
    noteNumberingPlugin(),
    sectionBreaksPlugin(() => host.locale()),
    fieldGuardPlugin(() => host.atomicFields?.() ?? false),
    ...host.fieldSelect ? [fieldSelectPlugin(host.fieldSelect)] : [],
    tableStructureGuardPlugin(),
    tableCellSelectionPlugin(),
    contentControlPlugin(() => host.contentLockAllowsFormatting?.() ?? false),
    contentControlViewPlugin(),
    formFieldGuardPlugin(() => host.model().protection),
    protectionPlugin(host),
    editableRegionViewPlugin(
      () => host.model().protection,
      () => host.reviewAuthor(),
      () => host.highlightEditableRegions?.() ?? true
    ),
    formFieldViewPlugin(() => host.model()),
    symbolFontPlugin(),
    positionalTabInputPlugin(),
    autoCorrectPlugin(
      () => host.model(),
      () => host.autoCorrectOptions()
    ),
    reviewRunMarksPlugin(() => host.reviewDisplayMode()),
    tabStopsPlugin(() => host.model()),
    keymap({
      "Mod-Alt-f": () => (host.insertNote("footnote"), true),
      "Mod-Alt-d": () => (host.insertNote("endnote"), true)
    }),
    runStylesPlugin(
      () => host.model(),
      () => host.reviewDisplayMode()
    ),
    paragraphStylesPlugin(
      () => host.model(),
      () => host.reviewDisplayMode(),
      (partName, contentType) => host.pictureUrl?.(partName, contentType)
    ),
    forcedTrackingPlugin(() => host.forceTrackChanges?.() ?? false),
    trackChangesPlugin(
      () => host.reviewAuthor(),
      () => !!host.model().trackChanges || forcesTrackChanges(host.model().protection) || (host.forceTrackChanges?.() ?? false),
      host.revisionIds,
      () => host.forceTrackChanges?.() ?? false
    ),
    // After tracked changes, which redo a deletion as a revision that keeps the text.
    bookmarkAnchorsPlugin(),
    bookmarkMarksPlugin(),
    reviewDisplayPlugin(
      () => host.reviewDisplayMode(),
      () => host.reviewMarkup?.() ?? DEFAULT_REVIEW_MARKUP,
      () => host.model()
    ),
    editorKeymap(
      () => host.showSearch(),
      () => host.model()
    ),
    ...host.collaborationPlugins
  ];
}

// src/docx/resize-handle.ts
function createResizeHandle(className, options) {
  let handle = document.createElement("span");
  return handle.className = className, handle.setAttribute("aria-hidden", "true"), handle.addEventListener("pointerdown", (event) => {
    if (!options.editable()) return;
    event.preventDefault(), event.stopPropagation();
    let startX = event.clientX, startY = event.clientY, start2 = options.size(), ratio = start2.height / Math.max(1, start2.width), element = options.zoomOf(), zoom = element.getBoundingClientRect().width / Math.max(1, element.offsetWidth) || 1, maxWidth = options.maxWidth?.() ?? Number.POSITIVE_INFINITY, width = start2.width, height = start2.height, move = (moveEvent) => {
      width = Math.min(
        maxWidth,
        Math.max(options.min, start2.width + (moveEvent.clientX - startX) / zoom)
      ), height = options.keepRatio(moveEvent) ? Math.max(options.min, width * ratio) : Math.max(options.min, start2.height + (moveEvent.clientY - startY) / zoom), options.preview(Math.round(width), Math.round(height));
    }, up = () => {
      window.removeEventListener("pointermove", move), window.removeEventListener("pointerup", up);
      let w = Math.round(width), h = Math.round(height);
      (w !== start2.width || h !== start2.height) && options.commit(w, h);
    };
    window.addEventListener("pointermove", move), window.addEventListener("pointerup", up);
  }), handle;
}
var MIN_SIZE = 4, memberOf = (decorations2) => decorations2.map((decoration) => decoration.spec.groupMember).find((index) => index !== void 0);
function createGroupMemberOverlay(view, dom, getPos, isSelected) {
  let node, member, frame = document.createElement("span");
  frame.className = "dve-group-member", frame.setAttribute("aria-hidden", "true");
  let size = () => ({
    widthPx: Number(node?.attrs.widthPx),
    heightPx: Number(node?.attrs.heightPx)
  }), spec = () => node ? shapeSpecOf(node) : void 0, boxOf2 = () => {
    let group = spec();
    return group && member !== void 0 ? groupMemberBox(group, member, size()) : void 0;
  }, zoom = () => dom.getBoundingClientRect().width / Math.max(1, dom.offsetWidth) || 1, place3 = (box) => {
    let group = spec(), child = group && member !== void 0 ? group.groupChildren?.[member] : void 0, turn = child ? groupMemberTransform(child) : {};
    frame.style.left = `${box.x}px`, frame.style.top = `${box.y}px`, frame.style.width = `${box.width}px`, frame.style.height = `${box.height}px`, frame.style.transform = turn.rotation ? `rotate(${turn.rotation}deg)` : "";
  }, handle = createResizeHandle("dve-group-member-handle", {
    editable: () => view.editable && member !== void 0,
    size: () => {
      let box = boxOf2();
      return { width: Math.round(box?.width ?? 0), height: Math.round(box?.height ?? 0) };
    },
    min: MIN_SIZE,
    keepRatio: (event) => event.shiftKey || !!spec()?.groupChildren?.[member]?.picture,
    zoomOf: () => dom,
    preview: (width, height) => {
      let box = boxOf2();
      box && place3({ ...box, width, height });
    },
    commit: (width, height) => {
      let box = boxOf2();
      box && editSelectedMember(view, { box: { ...box, width, height } });
    }
  });
  frame.append(handle);
  let drag = (event, start2) => {
    let scale = zoom(), moved = { ...start2 }, move = (next) => {
      moved = {
        ...start2,
        x: start2.x + (next.clientX - event.clientX) / scale,
        y: start2.y + (next.clientY - event.clientY) / scale
      }, place3(moved);
    }, up = () => {
      window.removeEventListener("pointermove", move), window.removeEventListener("pointerup", up), (moved.x !== start2.x || moved.y !== start2.y) && editSelectedMember(view, {
        box: { ...moved, x: Math.round(moved.x), y: Math.round(moved.y) }
      });
    };
    window.addEventListener("pointermove", move), window.addEventListener("pointerup", up);
  }, consumed = /* @__PURE__ */ new WeakSet();
  return dom.addEventListener("pointerdown", (event) => {
    let group = spec(), pos = getPos();
    if (event.button !== 0 || !isSelected() || pos === void 0 || !hasEditableMembers(group) || event.target instanceof Node && handle.contains(event.target)) return;
    let rect = dom.getBoundingClientRect(), scale = zoom(), point = { x: (event.clientX - rect.left) / scale, y: (event.clientY - rect.top) / scale }, index = groupMemberAt(group, point, size());
    if (index === void 0) {
      member !== void 0 && selectGroupMember(view, pos, void 0);
      return;
    }
    event.preventDefault(), event.stopPropagation(), consumed.add(event), index !== member && selectGroupMember(view, pos, index);
    let box = groupMemberBox(group, index, size());
    box && view.editable && drag(event, box);
  }), {
    element: frame,
    update(next, decorations2) {
      node = next, member = memberOf(decorations2);
      let box = boxOf2();
      frame.hidden = !box, box && place3(box);
    },
    owns: (event) => consumed.has(event) || event.target instanceof Node && frame.contains(event.target)
  };
}

// src/docx/shape-node-view.ts
var MIN_SIZE2 = 4;
function parseSpec(value) {
  if (typeof value == "string")
    try {
      return JSON.parse(value);
    } catch {
      return;
    }
}
function shapeNodeView(initial, view, getPos, theme, model = () => {
}, media, initialDecorations = []) {
  let node = initial, selected = false, dom = document.createElement("span"), holder = document.createElement("span");
  holder.className = "dve-shape-drawing";
  let handle = createResizeHandle("dve-shape-handle", {
    // Only a size the file can take: a shape the model writes, or a simple text box.
    editable: () => view.editable && !!(node.attrs.textBoxEditable || parseSpec(node.attrs.shape)?.editable),
    size: () => ({ width: Number(node.attrs.widthPx), height: Number(node.attrs.heightPx) }),
    min: MIN_SIZE2,
    keepRatio: () => false,
    zoomOf: () => dom,
    preview: (width, height) => {
      dom.style.width = `${width}px`, dom.style.height = `${height}px`;
    },
    commit: (width, height) => {
      let pos = getPos();
      pos !== void 0 && view.dispatch(
        view.state.tr.setNodeMarkup(pos, void 0, {
          ...node.attrs,
          widthPx: width,
          heightPx: height
        })
      );
    }
  }), member = createGroupMemberOverlay(view, dom, getPos, () => {
    let { selection } = view.state;
    return selection instanceof NodeSelection && selection.from === getPos();
  });
  dom.append(holder, handle, member.element), dom.contentEditable = "false";
  let pictureUrl2 = media && ((part, type) => media.urlFor(part, type)), decorations2 = initialDecorations, render = () => {
    paintShape(dom, holder, node, theme(), model(), selected, pictureUrl2), member.update(node, decorations2);
  };
  render();
  let unsubscribe = media?.onChange(render);
  return {
    dom,
    update(next, nextDecorations) {
      return next.type !== node.type || !next.attrs.shape ? false : (node = next, decorations2 = nextDecorations, render(), true);
    },
    selectNode: () => {
      selected = true, dom.classList.add("dve-shape-selected");
    },
    deselectNode: () => {
      selected = false, dom.classList.remove("dve-shape-selected");
    },
    stopEvent: (event) => event.target === handle || member.owns(event),
    ignoreMutation: () => true,
    ...unsubscribe ? { destroy: unsubscribe } : {}
  };
}

// src/docx/image-media.ts
function pictureType(partName, contentType) {
  let type = normalizeMimeType(contentType);
  return type?.startsWith("image/") ? type : imageContentType(partName);
}
var ImageMediaCache = class {
  constructor(lookup) {
    this.lookup = lookup;
  }
  lookup;
  urls = /* @__PURE__ */ new Map();
  listeners = /* @__PURE__ */ new Set();
  urlFor(partName, contentType) {
    let cached = this.urls.get(partName);
    if (cached) return cached;
    let bytes = this.lookup(partName);
    if (!bytes || typeof URL.createObjectURL != "function") return;
    let url = pictureUrl(bytes, pictureType(partName, contentType));
    return this.urls.set(partName, url), url;
  }
  release() {
    if (typeof URL.revokeObjectURL == "function")
      for (let url of this.urls.values()) URL.revokeObjectURL(url);
    this.urls.clear();
  }
  /** Refresh mounted images when their bytes arrive after the document reference. */
  refresh() {
    this.release();
    for (let listener of this.listeners) listener();
  }
  onChange(listener) {
    return this.listeners.add(listener), () => {
      this.listeners.delete(listener);
    };
  }
}, MIN_SIZE3 = 16;
function resizePicture(view, pos, widthPx, heightPx) {
  let node = view.state.doc.nodeAt(pos);
  if (!node || node.type !== schema.nodes.image) return;
  let selected = view.state.selection instanceof NodeSelection && view.state.selection.from === pos, tr = view.state.tr.setNodeMarkup(pos, void 0, {
    ...node.attrs,
    widthPx: Math.max(MIN_SIZE3, Math.round(widthPx)),
    heightPx: Math.max(MIN_SIZE3, Math.round(heightPx))
  });
  selected && tr.setSelection(NodeSelection.create(tr.doc, pos)), view.dispatch(closeHistory(tr));
}
function sizeOf(node, view, getPos, options) {
  return {
    editable: () => view.editable,
    size: () => ({ width: Number(node.attrs.widthPx), height: Number(node.attrs.heightPx) }),
    min: MIN_SIZE3,
    maxWidth: () => options.maxWidth?.() ?? Number.POSITIVE_INFINITY,
    commit: (width, height) => {
      let pos = getPos();
      pos !== void 0 && resizePicture(view, pos, width, height);
    }
  };
}
function chartNodeView(node, view, getPos, options) {
  let chart = DOMSerializer.renderSpec(document, chartNodeSpec(node, options.theme?.())).dom, dom = document.createElement("span");
  dom.className = "dve-chart-frame", dom.append(chart);
  let select = () => {
    let pos = getPos();
    return pos === void 0 ? false : (view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, pos))), true);
  };
  chart.addEventListener("dblclick", () => {
    view.editable && select() && options.editChart?.();
  }), chart.addEventListener("contextmenu", () => {
    let { selection } = view.state;
    selection instanceof NodeSelection && selection.from === getPos() || select();
  });
  let handle = createResizeHandle("dve-picture-handle", {
    ...sizeOf(node, view, getPos, options),
    keepRatio: (event) => event.shiftKey,
    zoomOf: () => chart,
    preview: (width, height) => {
      chart.style.width = `${width}px`, chart.style.height = `${height}px`;
    }
  });
  return dom.append(handle), {
    dom,
    ignoreMutation: () => true,
    selectNode: () => dom.classList.add("dve-chart-selected"),
    deselectNode: () => dom.classList.remove("dve-chart-selected"),
    stopEvent: (event) => event.target === handle
  };
}
function renderSpec(node) {
  return DOMSerializer.renderSpec(document, schema.nodes.image.spec.toDOM(node)).dom;
}
function imageNodeView(cache, options = {}) {
  return (node, view, getPos, decorations2 = []) => {
    if (node.attrs.ink || node.attrs.legacyInk) return inkNodeView(node);
    if (node.attrs.shape)
      return shapeNodeView(
        node,
        view,
        getPos,
        () => options.theme?.(),
        () => options.model?.(),
        cache,
        decorations2
      );
    let diagram = parseDiagram(node.attrs.diagram);
    if (diagram)
      return smartArtNodeView(
        node,
        diagram,
        options.theme?.(),
        options.locale?.(),
        (part) => cache.urlFor(part, imageContentType(part))
      );
    if (node.attrs.chart) return chartNodeView(node, view, getPos, options);
    let content = renderSpec(node);
    if (content.tagName !== "IMG") return { dom: content, ignoreMutation: () => true };
    let painted, urlFor = (part, type) => cache.urlFor(part, type), refresh = () => {
      painted = paintPicture(content, node, urlFor, painted, options.theme?.());
    };
    refresh();
    let unsubscribe = cache.onChange(refresh), dom = document.createElement("span");
    placePicture(dom, node), node.attrs.transform && dom.style.setProperty(
      "--dve-picture-transform",
      pictureTransformCss(JSON.parse(node.attrs.transform))
    ), dom.append(content), painted && dom.append(painted);
    let line = typeof node.attrs.signatureLine == "string" ? node.attrs.signatureLine : void 0, signed = line ? options.signedLine?.(line) : void 0;
    signed && dom.append(signed), dom.addEventListener("click", (event) => {
      if (event.target === handle || event.shiftKey || node.attrs.anchored && (event.ctrlKey || event.metaKey))
        return;
      let pos = getPos(), { selection } = view.state;
      pos === void 0 || selection instanceof NodeSelection && selection.from === pos || view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, pos)));
    }), dom.addEventListener("dblclick", () => {
      if (line && options.signLine) {
        options.signLine(line);
        return;
      }
      let pos = getPos();
      pos !== void 0 && view.editable && !node.attrs.payload && options.editPicture?.(pos);
    });
    let handle = createResizeHandle("dve-picture-handle", {
      ...sizeOf(node, view, getPos, options),
      keepRatio: () => true,
      zoomOf: () => dom,
      preview: (width, height) => {
        content.setAttribute("width", String(width)), content.setAttribute("height", String(height)), painted && (painted.setAttribute("width", String(width)), painted.setAttribute("height", String(height)));
      }
    });
    return dom.append(handle), {
      dom,
      destroy: unsubscribe,
      selectNode: () => dom.classList.add("dve-picture-selected"),
      deselectNode: () => dom.classList.remove("dve-picture-selected"),
      stopEvent: (event) => event.target === handle,
      ignoreMutation: () => true
    };
  };
}

// src/docx/body-image-node-views.ts
function bodyImageNodeViews(core) {
  return {
    image: imageNodeView(core.imageMedia, {
      editPicture: (pos) => core.inserts.pictureDialog.open(pos),
      editChart: () => core.formatDialogs.open("chartData"),
      maxWidth: () => core.contentWidth(),
      theme: () => core.model.theme,
      model: () => core.model,
      locale: () => core.locale,
      signedLine: (spec) => signedLineOverlay(core, spec),
      signLine: (spec) => {
        openSignDialog(core, spec);
      }
    })
  };
}

// src/docx/shadow-selection.ts
function ensureShadowSelection() {
  typeof ShadowRoot > "u" || (ShadowRoot.prototype.getSelection ??= function() {
    return this.ownerDocument.getSelection();
  });
}

// src/docx/editor-render.ts
function renderDocument(core) {
  let { paper, toolbar, canvas } = core.shell;
  if (!paper) return;
  resetStylePicker(toolbar), core.view?.destroy(), paper.replaceChildren(), core.pages.refreshPageStyles();
  let yjs = core.collab.yjs?.state(schema, { selectionVisible });
  !yjs && core.viewOptions.customization.forceTrackChanges && (core.model = withForcedTracking(core.model));
  let state = !yjs && core.detachedState || EditorState.create({
    doc: yjs?.doc ?? modelToDoc(core.model),
    plugins: bodyPlugins({
      model: () => core.model,
      locale: () => core.locale,
      autoCorrectOptions: () => core.viewOptions.proofing,
      pictureUrl: (partName, contentType) => core.imageMedia.urlFor(partName, contentType),
      reviewAuthor: () => core.reviewAuthor,
      forceTrackChanges: () => core.viewOptions.customization.forceTrackChanges,
      highlightEditableRegions: () => core.highlightEditableRegions,
      atomicFields: () => core.atomicFields,
      contentLockAllowsFormatting: () => core.contentLockAllowsFormatting,
      fieldSelect: (field2) => emit(core.element, "field-select", field2),
      reviewDisplayMode: () => core.reviewDisplayMode,
      reviewMarkup: () => core.reviewMarkup,
      insertNote: (kind) => core.parts.insertNote(kind, canvas, paper),
      // ProseMirror's Mod-f reaches here before the shortcut registry: honour `find: false`.
      showSearch: () => {
        !["read", "focus"].includes(core.pages.views.active) && !core.viewOptions.customization.shortcuts.has("find") && core.shell.searchPanel?.open();
      },
      pasteSpecial: () => core.formatDialogs.open("pasteSpecial"),
      pasteOptions: {
        container: () => core.shell.canvas?.closest(".dve-frame") ?? void 0,
        locale: () => core.locale
      },
      extraPlugins: core.inserts.plugins(),
      yjs: !!yjs,
      revisionIds: core.collab.ids,
      ...yjs && core.collab.yjs && {
        commentThreads: core.collab.yjs.comments.threadStore(core.collab.ids)
      },
      collaborationPlugins: [
        ...yjs?.plugins ?? [],
        ...core.collab.yjs ? [docxCollaborationStack().yjsPresence(core.collab.yjs.session, () => core.locale)] : [],
        ...core.collab.yjs ? [
          new Plugin({
            view: () => {
              let binding = core.collab.yjs, media = binding.media.observe(() => core.imageMedia.refresh()), comments = binding.comments.onChange(() => {
                binding.sharedComments && (core.model = { ...core.model, comments: binding.comments.all() }, core.notifyChange(), core.shell.review?.commentsPanel.refresh(), core.refreshControls());
              }), errors = binding.session.on("error", (error) => {
                isUpdateRefusal(error) || core.host.reportError(error);
              });
              return {
                destroy: () => {
                  media(), comments(), errors();
                }
              };
            }
          })
        ] : [],
        ...core.collab.client ? [core.collab.client.plugin] : [],
        ...core.collab.presence ? [core.collab.presence.client.plugin] : []
      ]
    })
  });
  ensureShadowSelection(), core.view = new EditorView(paper, {
    state,
    attributes: { spellcheck: String(core.viewOptions.proofing.spellCheck) },
    editable: () => core.canEditBody(),
    handleScrollToSelection: () => core.pages.viewMode === "print",
    dispatchTransaction(transaction) {
      let view = this;
      view.isDestroyed || (core.view = view, core.applyTransaction(transaction));
    },
    nodeViews: bodyImageNodeViews(core),
    handleDOMEvents: { mousedown: selectOnDrawingMouseDown },
    decorations: secondaryDrawingDecorations,
    handleClick: (view, pos, event) => core.inserts.handleClick(view, pos, event),
    // A click on an equation puts the caret in it (its editing box), display or inline.
    handleClickOn: (view, _pos, node, nodePos, event) => node.type !== schema.nodes.equation || !view.editable || event.detail > 1 ? false : (view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, nodePos))), core.inserts.equations.sync(true), true),
    handleDoubleClickOn: (view, _pos, node, nodePos) => {
      if (node.type !== schema.nodes.equation || !view.editable) return false;
      let { selection } = view.state;
      return (!(selection instanceof NodeSelection) || selection.from !== nodePos) && view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, nodePos))), core.formatDialogs.open("equation"), true;
    }
  }), registerTableRevisionResolver(
    core.view,
    () => core.model,
    (model) => core.model = model
  ), registerCellMarkResolver(
    core.view,
    () => core.model,
    (model) => core.model = model
  ), yjs && (core.model = docToModel(core.view.state.doc, core.model)), core.collab.yjs?.sharedComments && (core.model = { ...core.model, comments: core.collab.yjs.comments.all() }), core.detachedState = void 0, core.inserts.syncPaper(), core.parts.render(canvas, paper), core.pages.relayout(true), core.refreshControls(), core.scheduleCollaborationSend();
}
function selectionVisible(view) {
  try {
    let viewport = view.dom.ownerDocument.defaultView, rect = view.coordsAtPos(view.state.selection.head);
    return !!(viewport && rect.bottom >= 0 && rect.right >= 0 && rect.left <= viewport.innerWidth && rect.top <= viewport.innerHeight);
  } catch {
    return false;
  }
}
function dispatchDocumentError(element, cause) {
  let error = cause instanceof Error ? cause : new Error(String(cause));
  emit(
    element,
    "document-error",
    isUpdateRefusal(error) ? new UpdateRefusedError(
      error.code,
      error.detail,
      translateCollabText(
        error.message,
        normalizeEditorLocale(element.locale)
      )
    ) : error
  );
}

// src/docx/collaboration-types.ts
var OFF_STATE = Object.freeze({
  active: false,
  roomId: void 0,
  status: "off",
  synced: false,
  people: []
});

// src/docx/collaboration-room.ts
var DocxRoom = class {
  constructor(host) {
    this.host = host;
  }
  host;
  #wanted;
  /** Bumped by every leave, so a join still waiting for its session is abandoned. */
  #epoch = 0;
  #pending;
  #mine;
  #cancelWait;
  #watching;
  /** The collaboration stack is downloading for a join. */
  #preparing = false;
  /** The options of the declarative `collaboration` property, if set. */
  get wanted() {
    return this.#wanted;
  }
  /** Joined or joining through the property. */
  get busy() {
    return this.#pending !== void 0 || this.#mine !== void 0;
  }
  /** The session of a join still waiting to bind, for `reconnectCollaboration`. */
  get pendingSession() {
    return this.#pending?.session;
  }
  /** Declarative sharing: while set, the open document is shared; undefined leaves. */
  want(options) {
    options !== this.#wanted && (this.#wanted = options, this.leave(), this.resume());
  }
  /** Forgets the property and leaves. True when there was anything to leave. */
  stop() {
    let had = this.busy || this.#wanted !== void 0;
    return this.#wanted = void 0, this.leave(), had;
  }
  /** Leaves before the document is replaced; true when it was shared through the property. */
  suspend() {
    let was = this.busy;
    return this.leave(), was;
  }
  /** Joins the wanted room with the document now open. */
  resume() {
    let wanted = this.#wanted;
    if (!(!wanted || this.busy || !this.host.ready() || this.host.loading())) {
      if (!docxCollaborationReady()) {
        if (this.#preparing) return;
        this.#preparing = true, prepareDocxCollaboration().then(
          () => {
            this.#preparing = false, this.resume();
          },
          (cause) => {
            this.#preparing = false, this.#wanted && this.host.error(asError(cause));
          }
        );
        return;
      }
      this.#join(wanted).catch((cause) => this.host.error(asError(cause)));
    }
  }
  /** The Yjs binding started or stopped (through the property or `startYjsCollaboration`). */
  yjsChanged(session) {
    if (session) this.#watch(session, false);
    else {
      let mine = this.#mine;
      this.#mine = void 0, this.#unwatch(), mine?.owned && mine.session.destroy();
    }
    this.#changed();
  }
  state() {
    return this.#watching ? collaborationStateOf(this.#watching.session) : OFF_STATE;
  }
  async #join(options) {
    let epoch = this.#epoch, opened = docxCollaborationStack().openCollaborationSession(options, {
      defaultName: sanitizeUserName(this.host.author(), "Author"),
      broadcastPrefix: "ooxml-docx:"
    });
    this.#pending = opened, this.#watch(opened.session, opened.owned), this.#changed();
    try {
      let create = options.intent !== "join";
      if (await this.#until(opened.session, create), epoch !== this.#epoch) return;
      if (!this.host.ready()) {
        this.leave();
        return;
      }
      this.#pending = void 0, this.#mine = opened, this.host.join(opened.session, {
        documentId: options.roomId || opened.session.roomId,
        initializeIfEmpty: create,
        ...create && !opened.session.synced ? { seedWithoutSync: !0 } : {}
      });
    } catch (cause) {
      throw epoch === this.#epoch && this.leave(), cause;
    }
  }
  /** Resolves once the room exchanged state, or (for a creator) once the write gate opened. */
  #until(session, create) {
    return new Promise((resolve) => {
      let stops = [], done = () => {
        for (let stop of stops) stop();
        this.#cancelWait = void 0, resolve();
      }, check = () => {
        (session.synced || create && session.gate.isOpen()) && done();
      };
      this.#cancelWait = done, stops.push(session.on("synced", check), session.on("ready", check)), check();
    });
  }
  /** Leaves the room; a session the host passed in stays alive, one made here is destroyed. */
  leave() {
    this.#epoch++, this.#cancelWait?.();
    let pending = this.#pending;
    if (this.#pending = void 0, this.#mine)
      try {
        this.host.leave();
      } finally {
        let mine = this.#mine;
        this.#mine = void 0, mine?.owned && mine.session.destroy();
      }
    pending && (this.#unwatch(), pending.owned && pending.session.destroy(), this.#changed());
  }
  #watch(session, reportErrors) {
    if (this.#watching?.session === session) return;
    this.#unwatch();
    let stops = [onCollaborationStateChange(session, () => this.#changed())];
    stops.push(
      session.on("error", (error) => {
        (reportErrors || isUpdateRefusal(error)) && this.host.error(error);
      })
    ), this.#watching = {
      session,
      stop: () => {
        for (let stop of stops) stop();
      }
    };
  }
  #unwatch() {
    this.#watching?.stop(), this.#watching = void 0;
  }
  #changed() {
    this.host.changed(this.state());
  }
};
function joinYjs(core, session, options) {
  if (!core.view) throw new Error("Mount and load the document before starting collaboration.");
  core.collab.startYjs(session, core.view.state.doc, {
    ...options,
    initialMedia: new Map([...options.initialMedia ?? [], ...core.inserts.pendingMedia]),
    initialComments: options.initialComments ?? core.model.comments ?? []
  }), core.loadGeneration++, core.fileGeneration++, core.detachedState = void 0, renderDocument(core), core.roleChanged();
}
function leaveYjs(core) {
  let yjs = core.collab.yjs;
  if (yjs) {
    core.model = docToModel(yjs.state(schema).doc, core.model), yjs.sharedComments && (core.model = { ...core.model, comments: yjs.comments.all() });
    for (let [name, part] of yjs.media.all()) core.inserts.pendingMedia.set(name, part);
  }
  core.collab.stop(), core.detachedState = void 0, core.element.isConnected && renderDocument(core), core.roleChanged();
}
function roomFor(core) {
  return new DocxRoom({
    ready: () => !!core.view,
    loading: () => core.loading,
    author: () => core.reviewAuthor,
    join: (session, options) => joinYjs(core, session, options),
    leave: () => leaveYjs(core),
    error: (error) => dispatchDocumentError(core.element, error),
    changed: (state) => emit(core.element, "collaboration-change", state)
  });
}
function asError(error) {
  return error instanceof Error ? error : new Error(String(error));
}
var SharedBuildingBlocks = class {
  #store;
  #entries = [];
  #loading;
  #generation = 0;
  changed;
  constructor(changed) {
    this.changed = changed;
  }
  get store() {
    return this.#store;
  }
  /** Uses `store` from now on and reads its entries; none clears the shared entries. */
  set store(store) {
    store !== this.#store && (this.#store = store, this.#generation++, this.#entries = [], this.#loading = void 0, store ? this.load() : this.changed());
  }
  entries() {
    return this.#entries;
  }
  /** Reads the store (once per store; `force` re-reads, as the Organizer does when it opens). */
  load(force = false) {
    let store = this.#store;
    if (!store) return Promise.resolve();
    if (this.#loading && !force) return this.#loading;
    let generation = this.#generation, loading3 = (async () => {
      let value;
      try {
        value = await store.read();
      } catch {
        value = void 0;
      }
      generation === this.#generation && (this.#entries = parseSharedBuildingBlocks(value), this.changed());
    })();
    return this.#loading = loading3, loading3;
  }
  /** Adds or replaces an entry (same name, gallery and category) and writes the store. */
  save(entry) {
    let key3 = glossaryEntryKey(entry);
    return this.#write([...this.#entries.filter((item) => glossaryEntryKey(item) !== key3), entry]);
  }
  remove(key3) {
    return this.#write(this.#entries.filter((item) => glossaryEntryKey(item) !== key3));
  }
  async #write(entries) {
    let store = this.#store;
    if (!store) return;
    let value = sharedBuildingBlocksValue(entries);
    this.#entries = value.entries, this.changed(), await store.write(structuredClone(value));
  }
};

// src/docx/lazy-dialog.ts
function lazyDialog(load, failed) {
  let element = document.createElement("div");
  element.style.display = "contents";
  let real, loading3, locale, pending, get = () => loading3 ??= load().then(
    (dialog) => (real = dialog, element.append(dialog.element), locale && dialog.setLocale(locale), dialog),
    (cause) => {
      throw loading3 = void 0, cause;
    }
  );
  return {
    element,
    open(opener) {
      if (real) {
        real.open(opener);
        return;
      }
      if (pending) return;
      let token = pending = {};
      get().then(
        (dialog) => {
          pending === token && (pending = void 0, element.isConnected && dialog.open(opener));
        },
        (cause) => {
          pending === token && (pending = void 0, failed?.(cause instanceof Error ? cause : new Error(String(cause))));
        }
      );
    },
    close() {
      pending = void 0, real?.close();
    },
    setLocale(value) {
      locale = value, real?.setLocale(value);
    },
    get isOpen() {
      return pending !== void 0 || (real?.isOpen ?? false);
    }
  };
}
function blockPageNumbers(model, measurer = createCanvasMeasurer(), layout = layoutDocumentModel(model, measurer)) {
  let { pages } = layout, numbers = pageNumbers(model, pages), result = /* @__PURE__ */ new Map();
  return pages.forEach((page, index) => {
    let number2 = numbers[index];
    if (number2 !== void 0)
      for (let column of page.columns)
        for (let block of column.blocks)
          result.has(block.blockId) || result.set(block.blockId, number2);
  }), result;
}
var contentWidthTwips = (model) => twipsFromPixels(model.page.width - model.page.marginLeft - model.page.marginRight);
function tocParagraphs(model, start2, end3, instruction, measurer) {
  let counter = 0, code = instruction ?? DEFAULT_TOC_INSTRUCTION, linked = tocHyperlinks(code) ? tocBookmarks(model, tocEntries(model, code)) : void 0, options = {
    instruction: code,
    contentWidthTwips: contentWidthTwips(model),
    newId: () => `dve-toc-draft-${++counter}`,
    ...linked ? { bookmarks: linked.bookmarks } : {}
  }, draft = buildTableOfContents(model, options), blocks = [...model.blocks];
  blocks.splice(start2, end3 - start2 + 1, ...draft);
  let numbers = blockPageNumbers({ ...model, blocks }, measurer);
  return {
    paragraphs: buildTableOfContents(model, { ...options, pageNumbers: numbers, newId: () => "" }),
    added: linked?.added ?? /* @__PURE__ */ new Map()
  };
}
function replaceBlocks(tr, model, start2, end3, { paragraphs, added }) {
  let { doc } = tr, from = 0;
  for (let index = 0; index < start2; index++) from += doc.child(index).nodeSize;
  let to = from;
  for (let index = start2; index <= end3; index++) to += doc.child(index).nodeSize;
  let content = modelToDoc({ ...model, blocks: paragraphs }).content;
  markGenerated(tr, content).replaceWith(from, to, content), tr.doc.descendants((node, pos) => {
    let name = node.type.name === "paragraph" ? added.get(String(node.attrs.id)) : void 0;
    return name && tr.setNodeMarkup(pos, void 0, {
      ...node.attrs,
      bookmarks: [...node.attrs.bookmarks ?? [], name]
    }), node.type.name !== "paragraph";
  });
}
var figuresFilter = (label) => label ? (instruction) => tocCaptionLabel(instruction)?.toLowerCase() === label.toLowerCase() : void 0;
function insertTableOfContents(view, model, measurer, levels = 3, captionLabel) {
  let { $from } = view.state.selection, index = $from.index(0), current2 = view.state.doc.maybeChild(index), end3 = current2?.type.name === "paragraph" && current2.content.size === 0 ? index : index - 1, depth = Math.min(9, Math.max(1, Math.floor(levels))), instruction = captionLabel ? tableOfFiguresInstruction(captionLabel) : ` TOC \\o "1-${depth}" \\h \\z \\u `, tr = view.state.tr;
  replaceBlocks(tr, model, index, end3, tocParagraphs(model, index, end3, instruction, measurer)), view.dispatch(closeHistory(tr).scrollIntoView());
}
function updateTableOfContents(view, model, measurer, captionLabel) {
  if (!view.editable) return false;
  let tr = view.state.tr;
  return refreshTableOfContents(tr, model, measurer, captionLabel) ? (view.dispatch(closeHistory(tr).scrollIntoView()), true) : false;
}
function refreshTableOfContents(tr, model, measurer, captionLabel) {
  let found = findTableOfContents(model.blocks, figuresFilter(captionLabel));
  if (!found) return false;
  let toc = tocParagraphs(model, found.start, found.end, found.instruction, measurer), firstParagraph = toc.paragraphs[0], lastParagraph = toc.paragraphs.at(-1);
  return !firstParagraph || !lastParagraph ? false : (firstParagraph.runs.unshift(...found.before), lastParagraph.runs.push(...found.after), replaceBlocks(tr, model, found.start, found.end, toc), true);
}
function removeTableOfContents(view, model, captionLabel) {
  let found = findTableOfContents(model.blocks, figuresFilter(captionLabel));
  if (!found || !view.editable) return false;
  let { doc } = view.state, from = 0;
  for (let index = 0; index < found.start; index++) from += doc.child(index).nodeSize;
  let to = from;
  for (let index = found.start; index <= found.end; index++) to += doc.child(index).nodeSize;
  let leftover = [...found.before, ...found.after].filter((run) => run.text), content = leftover.length ? modelToDoc({
    ...model,
    blocks: [{ type: "paragraph", id: "", runs: leftover }]
  }).content : void 0, tr = content ? view.state.tr.replaceWith(from, to, content) : view.state.tr.delete(from, to);
  return view.dispatch(closeHistory(tr).scrollIntoView()), true;
}
var TYPES = [
  ["readOnly", "No changes (Read only)"],
  ["trackedChanges", "Tracked changes"],
  ["comments", "Comments"],
  ["forms", "Filling in forms"]
], STYLE = `.dve-restrict-pane{flex:0 0 300px;min-width:0;max-width:40vw;display:flex;flex-direction:column;overflow:auto;background:var(--surface,#fff);border-left:1px solid var(--line,#ddd);font:13px/1.4 'Segoe UI',sans-serif;color:var(--ink,#222)}
.dve-restrict-pane[hidden]{display:none}.dve-restrict-head{display:flex;justify-content:space-between;align-items:center;padding:12px}.dve-restrict-head button{border:0;background:none;color:inherit;font-size:20px;cursor:pointer}.dve-restrict-body{padding:0 12px 12px;display:flex;flex-direction:column;gap:8px}.dve-restrict-body fieldset{border:0;border-top:1px solid var(--line,#ddd);margin:0;padding:8px 0;display:flex;flex-direction:column;gap:6px}.dve-restrict-body legend{font-weight:600;padding:0 4px 0 0}.dve-restrict-body label{display:flex;flex-direction:column;gap:2px}.dve-restrict-body label.dve-dialog-check{flex-direction:row;align-items:center;gap:6px}.dve-restrict-body p{margin:0;color:var(--muted,#666)}.dve-restrict-actions{display:flex;gap:8px;flex-wrap:wrap}`, password = () => {
  let input = textInput();
  return input.type = "password", input.autocomplete = "new-password", input;
};
function createRestrictEditingPane(host) {
  let element = document.createElement("aside");
  element.className = "dve-restrict-pane", element.setAttribute("aria-label", "Restrict editing"), element.dataset.title = "Restrict editing", element.hidden = true;
  let locale = "en", messages = [document.createElement("p"), document.createElement("p")];
  for (let message of messages) message.setAttribute("role", "alert");
  let say = (key3) => {
    for (let message of messages) message.textContent = key3 ? translate(locale, key3) : "";
  }, formatting = checkbox("Limit formatting to a selection of styles"), restrict = checkbox("Allow only this type of editing in the document"), type = selectOf(TYPES);
  type.setAttribute("aria-label", "Allow only this type of editing in the document");
  let everyone = checkbox("Everyone"), first = password(), again = password(), secret = password(), start2 = dialogButton("Yes, start enforcing protection", true), stop = dialogButton("Stop protection", true), highlights = [], regionControls = () => {
    let highlight = checkbox("Highlight the regions I can edit"), find = dialogButton("Find next region I can edit");
    return highlights.push(highlight.input), highlight.input.addEventListener("change", () => host.setHighlight(highlight.input.checked)), find.addEventListener("click", () => {
      let view = host.view(), range = view && nextEditableRegion(view.state, host.user());
      if (!view || !range) return say("There are no regions you can edit");
      say(""), view.dispatch(view.state.tr.setSelection(range).scrollIntoView()), view.focus();
    }), [find, highlight.wrapper];
  }, enforcedView = [
    fieldset("Editing restrictions", messages[0]),
    fieldset("Exceptions (optional)", ...regionControls()),
    labelled("Password", secret),
    stop
  ], settingsView = [
    fieldset("Formatting restrictions", formatting.wrapper),
    fieldset("Editing restrictions", restrict.wrapper, type),
    fieldset("Exceptions (optional)", everyone.wrapper, ...regionControls()),
    fieldset(
      "Start enforcement",
      labelled("Enter new password (optional)", first),
      labelled("Reenter password to confirm", again),
      messages[1],
      start2
    )
  ], head = document.createElement("div");
  head.className = "dve-restrict-head";
  let title = document.createElement("strong");
  title.textContent = "Restrict editing";
  let closeButton = document.createElement("button");
  closeButton.type = "button", closeButton.textContent = "\xD7", closeButton.setAttribute("aria-label", "Close");
  let body = document.createElement("div");
  body.className = "dve-restrict-body";
  let style = document.createElement("style");
  style.textContent = STYLE, head.append(title, closeButton);
  let close2 = () => {
    element.hidden = true, element.replaceChildren(), focusView(host.view());
  }, enforced = () => {
    let protection = host.protection();
    return !!(protection?.enforced && protection.edit !== "none");
  }, selectionIsEditable = () => {
    let view = host.view();
    if (!view) return false;
    let { from, to } = view.state.selection;
    return from < to && (editRestrictionKey.getState(view.state) ?? []).some(
      (range) => range.group === "everyone" && range.from <= from && range.to >= to
    );
  }, render = () => {
    say("");
    let protection = host.protection(), current2 = enforced();
    body.replaceChildren(...current2 ? enforcedView : settingsView);
    for (let input of highlights) input.checked = host.highlight();
    if (current2)
      secret.value = "", secret.parentElement.hidden = !protection?.password && !protection?.unverifiablePassword, say("The document is protected");
    else {
      formatting.input.checked = !!protection?.formatting;
      let edit = protection?.edit;
      restrict.input.checked = !!(edit && edit !== "none"), type.value = edit && edit !== "none" ? edit : "readOnly", type.disabled = !restrict.input.checked, first.value = again.value = "", everyone.input.checked = selectionIsEditable();
    }
    localizeElement(element, locale), title.textContent = translate(locale, "Restrict editing"), closeButton.setAttribute("aria-label", translate(locale, "Close"));
  };
  return restrict.input.addEventListener("change", () => {
    type.disabled = !restrict.input.checked;
  }), everyone.input.addEventListener("change", () => {
    let view = host.view();
    if (!view) return;
    let result = setEditableRegion(view.state, everyone.input.checked);
    "tr" in result ? (view.dispatch(result.tr), say("")) : (everyone.input.checked = selectionIsEditable(), say(
      result.error === "empty" ? "Select text first" : "This exception continues into another paragraph; change it in Word"
    ));
  }), start2.addEventListener("click", () => {
    let edit = restrict.input.checked ? type.value : "none";
    if (edit === "none") return say("Choose the type of editing to allow");
    if (first.value !== again.value) return say("The passwords do not match");
    host.apply(
      enforceProtection(edit, {
        ...first.value && { password: first.value },
        ...formatting.input.checked && { formatting: true }
      })
    );
    let view = host.view();
    edit === "trackedChanges" && view && !view.state.doc.attrs.trackChanges && view.dispatch(view.state.tr.setDocAttribute("trackChanges", true)), render();
  }), stop.addEventListener("click", () => {
    let protection = host.protection(), verdict = verifyProtectionPassword(protection, secret.value);
    if (verdict === void 0)
      return say("This protection uses a password that cannot be checked here");
    if (!verdict) return say("Incorrect password");
    host.apply(
      protection && {
        edit: protection.edit,
        enforced: false,
        ...protection.formatting && { formatting: true }
      }
    ), render();
  }), closeButton.addEventListener("click", close2), element.addEventListener("keydown", (event) => {
    event.key === "Escape" && close2();
  }), {
    element,
    get isOpen() {
      return !element.hidden;
    },
    open() {
      element.replaceChildren(style, head, body), render(), element.hidden = false, element.querySelector("input, select, button")?.focus();
    },
    close: close2,
    setLocale(value) {
      locale = value, element.hidden || render();
    }
  };
}

// src/docx/format-dialogs.ts
var loadSet = () => import('./format-dialog-set-E7O7WNDV.js'), chartDialogs = () => Promise.all([import('./chart-dialogs-OTIU5ATU.js'), loadDocxChartPainter()]).then(([dialogs]) => dialogs), FormatDialogs = class {
  constructor(host) {
    this.host = host;
    let charts = { view: () => host.view(), theme: () => host.theme?.() }, failed = (error) => host.reportError?.(error), lazy = (load) => lazyDialog(load, failed), restoreFocus = () => focusView(host.view());
    this.dialogs = {
      font: lazy(
        () => loadSet().then(
          (m) => m.createFontDialog(
            () => host.view(),
            () => host.historyView?.() ?? host.view(),
            () => host.fontFamilies?.()
          )
        )
      ),
      paragraph: lazy(
        () => loadSet().then(
          (m) => m.createParagraphDialog(
            () => host.view(),
            () => host.model()
          )
        )
      ),
      bookmark: lazy(() => loadSet().then((m) => m.createBookmarkDialog(() => host.view()))),
      caption: lazy(
        () => loadSet().then(
          (m) => m.createCaptionDialog(
            () => host.view(),
            () => host.model()
          )
        )
      ),
      crossReference: lazy(
        () => loadSet().then(
          (m) => m.createCrossReferenceDialog(
            () => host.view(),
            () => host.model(),
            (id) => blockPageNumbers(host.model()).get(id)
          )
        )
      ),
      zoom: lazy(
        () => loadSet().then(
          (m) => m.createZoomDialog({
            ...host.zoom ?? {
              percent: () => 100,
              setPercent: () => {
              },
              fitPercent: () => 100,
              fit: () => {
              }
            },
            restoreFocus
          })
        )
      ),
      pageSetup: lazy(
        () => loadSet().then(
          (m) => m.createPageSetupDialog({
            ...host.pageSetup ?? {
              section: () => {
              },
              canEdit: () => false,
              apply: () => {
              }
            },
            restoreFocus
          })
        )
      ),
      borders: lazy(() => loadSet().then((m) => m.createBordersDialog(() => host.view()))),
      tableProperties: lazy(
        () => loadSet().then((m) => m.createTablePropertiesDialog(() => host.view()))
      ),
      splitCells: lazy(() => loadSet().then((m) => m.createSplitCellsDialog(() => host.view()))),
      deleteCells: lazy(
        () => loadSet().then((m) => m.createCellsDialog("delete", () => host.view()))
      ),
      insertCells: lazy(
        () => loadSet().then((m) => m.createCellsDialog("insert", () => host.view()))
      ),
      pasteSpecial: lazy(
        () => loadSet().then((m) => m.createPasteSpecialDialog(() => host.view()))
      ),
      watermark: lazy(
        () => import('./watermark-dialog-YUDVNQ47.js').then(
          (m) => m.createWatermarkDialog({
            ...host.watermark ?? {
              current: () => {
              },
              canEdit: () => false,
              apply: () => {
              }
            },
            restoreFocus
          })
        )
      ),
      pageBorders: lazy(
        () => loadSet().then(
          (m) => m.createPageBordersDialog({
            ...host.pageBorders ?? {
              section: () => {
              },
              canEdit: () => false,
              apply: () => {
              }
            },
            restoreFocus
          })
        )
      ),
      textBox: lazy(() => loadSet().then((m) => m.createTextBoxDialog(() => host.view()))),
      contentControl: lazy(
        () => loadSet().then((m) => m.createContentControlDialog(() => host.view()))
      ),
      equation: lazy(
        () => loadSet().then((m) => m.createEquationDialog(() => host.view(), host.reportError))
      ),
      shapeText: lazy(() => loadSet().then((m) => m.createShapeTextDialog(() => host.view()))),
      lineNumbers: lazy(
        () => loadSet().then(
          (m) => m.createLineNumberDialog({
            ...host.lineNumbers ?? {
              section: () => {
              },
              canEdit: () => false,
              apply: () => {
              }
            },
            restoreFocus
          })
        )
      ),
      dropCap: lazy(() => loadSet().then((m) => m.createDropCapDialog(() => host.view()))),
      convertNotes: lazy(
        () => loadSet().then(
          (m) => m.createConvertNotesDialog({
            ...host.convertNotes ?? {
              counts: () => ({ footnotes: 0, endnotes: 0 }),
              canEdit: () => false,
              apply: () => {
              }
            },
            restoreFocus
          })
        )
      ),
      columns: lazy(
        () => loadSet().then(
          (m) => m.createColumnsDialog({
            ...host.columns ?? {
              section: () => {
              },
              canEdit: () => false,
              apply: () => {
              }
            },
            gutterAtTop: () => host.model()?.gutterAtTop,
            restoreFocus
          })
        )
      ),
      multilevelList: lazy(
        () => loadSet().then(
          (m) => m.createMultilevelListDialog(
            () => host.view(),
            () => host.model(),
            () => host.canDefineList?.() ?? true
          )
        )
      ),
      // The chart dialogs, and the painter of the chart they insert, load on first use.
      insertChart: lazy(() => chartDialogs().then((m) => m.createChartTypeDialog(charts, false))),
      changeChartType: lazy(
        () => chartDialogs().then((m) => m.createChartTypeDialog(charts, true))
      ),
      chartData: lazy(() => chartDialogs().then((m) => m.createChartDataDialog(charts))),
      restrictEditing: createRestrictEditingPane({
        view: () => host.reviewView ? host.reviewView() : host.view(),
        protection: () => host.restrictEditing?.protection(),
        apply: (protection) => host.restrictEditing?.apply(protection),
        user: () => host.restrictEditing?.user() ?? "Author",
        highlight: () => host.restrictEditing?.highlight() ?? true,
        setHighlight: (on2) => host.restrictEditing?.setHighlight(on2)
      }),
      inspectDocument: lazyDialog(
        () => import('./document-inspector-dialog-4PUGUNLG.js').then(
          (m) => m.createDocumentInspectorDialog({
            model: () => host.model(),
            ...host.inspector ?? { blocked: () => "readOnly", remove: () => false },
            restoreFocus: () => focusView(host.view())
          })
        ),
        failed
      ),
      tracking: lazy(
        () => loadSet().then(
          (m) => m.createReviewOptionsDialog(() => host.reviewView ? host.reviewView() : host.view())
        )
      )
    };
  }
  host;
  dialogs;
  /** The Restrict Editing pane docks beside the page; the shell mounts it, not the frame. */
  get restrictEditingPane() {
    return this.dialogs.restrictEditing.element;
  }
  get elements() {
    return Object.values(this.dialogs).map((dialog) => dialog.element);
  }
  get list() {
    return Object.values(this.dialogs);
  }
  /** Opens `kind`, closing the other one first. */
  open(requested, opener) {
    let view = this.host.view(), kind = requested === "shapeText" && view && selectedTextBox(view.state) ? "textBox" : requested;
    for (let [name, dialog] of Object.entries(this.dialogs))
      name !== kind && dialog.isOpen && dialog.close();
    this.dialogs[kind].open(opener);
  }
  closeAll() {
    for (let dialog of this.list) dialog.isOpen && dialog.close();
  }
  setLocale(locale) {
    for (let dialog of this.list) dialog.setLocale(locale);
  }
};
function documentInformationRemoval(state, model, categories) {
  let next = removeDocumentInformation(model, categories);
  if (next === model) return null;
  let doc = modelToDoc(next), current2 = state.doc, tr = closeHistory(state.tr), start2 = current2.content.findDiffStart(doc.content);
  if (start2 !== null) {
    let end3 = current2.content.findDiffEnd(doc.content), overlap = Math.max(0, start2 - Math.min(end3.a, end3.b));
    tr.replace(start2, end3.a + overlap, doc.slice(start2, end3.b + overlap));
  }
  for (let [key3, value] of Object.entries(doc.attrs))
    current2.attrs[key3] !== value && tr.setDocAttribute(key3, value);
  return tr.docChanged ? tr.setMeta(trackChangesPluginKey, { tracked: true, replay: true }) : null;
}
function removalBlocked(model, category, editable2) {
  if (!editable2) return "readOnly";
  if (category === "comments" && forcesTrackChanges(model.protection)) return "protected";
}
function inspectorActions(editor) {
  let editable2 = () => !!editor.view()?.editable && editor.canEdit();
  return {
    blocked: (category) => removalBlocked(editor.model(), category, editable2()),
    remove: (category) => {
      let view = editor.view();
      if (!view || removalBlocked(editor.model(), category, editable2())) return false;
      try {
        let tr = documentInformationRemoval(view.state, editor.model(), [category]);
        return tr && view.dispatch(tr), !inspectDocument(editor.model(), [category])[0]?.findings.length;
      } catch (cause) {
        return editor.reportError(cause), false;
      }
    }
  };
}
function syncFormatControls(toolbar, state) {
  let marked = /* @__PURE__ */ new Map();
  for (let key3 of ["bold", "italic", "underline", "strike", "verticalAlign"])
    marked.set(key3, /* @__PURE__ */ new Set());
  let addMarks = (marks3) => {
    for (let key3 of ["bold", "italic", "underline", "strike"])
      marked.get(key3).add(marks3.some((mark2) => mark2.type.name === key3));
    let align2 = marks3.find((mark2) => mark2.type.name === "verticalAlign");
    marked.get("verticalAlign").add(!!align2);
  };
  if (state.selection.empty) addMarks(state.storedMarks || state.selection.$from.marks());
  else {
    let found = false;
    for (let { $from, $to } of state.selection.ranges)
      $from.pos !== $to.pos && state.doc.nodesBetween($from.pos, $to.pos, (node) => {
        node.isText && (found = true, addMarks(node.marks));
      });
    found || addMarks(state.selection.$from.marks());
  }
  let labels2 = {
    bold: "Bold",
    italic: "Italic",
    underline: "Underline",
    strike: "Strikethrough"
  };
  for (let [key3, label] of Object.entries(labels2)) {
    let values = marked.get(key3);
    findLocalizedControl(toolbar, label)?.setAttribute(
      "aria-pressed",
      String(values.size === 1 && values.has(true))
    );
  }
  findLocalizedControl(toolbar, "Character border")?.setAttribute(
    "aria-pressed",
    String(characterBorderState(state) === true)
  );
  let superButton = findLocalizedControl(toolbar, "Superscript"), subButton = findLocalizedControl(toolbar, "Subscript"), align = selectionScript(state);
  superButton?.setAttribute("aria-pressed", String(align === "superscript")), subButton?.setAttribute("aria-pressed", String(align === "subscript"));
}
function syncParagraphControls(toolbar, state) {
  let values = {
    "Spacing before": /* @__PURE__ */ new Set(),
    "Spacing after": /* @__PURE__ */ new Set(),
    "Line spacing": /* @__PURE__ */ new Set()
  }, add = (attrs) => {
    values["Spacing before"].add(String(attrs.spacingBeforeTwips ?? "inherited")), values["Spacing after"].add(String(attrs.spacingAfterTwips ?? "inherited")), values["Line spacing"].add(lineSpacingValue(attrs));
  };
  state.selection.empty ? add(state.selection.$from.parent.attrs) : state.doc.nodesBetween(state.selection.from, state.selection.to, (node) => {
    node.type.name === "paragraph" && add(node.attrs);
  });
  for (let label of Object.keys(values)) {
    let control = findLocalizedControl(toolbar, label);
    if (!control) continue;
    let distinct = [...values[label]];
    if (label === "Line spacing")
      for (let value2 of distinct) {
        if ([...control.options].some((option2) => option2.value === value2)) continue;
        let option = document.createElement("option");
        option.value = value2, option.textContent = lineSpacingLabel(value2), control.append(option);
      }
    if (distinct.length !== 1) {
      let mixed = control.querySelector('option[value="mixed"]');
      mixed || (mixed = document.createElement("option"), mixed.value = "mixed", mixed.textContent = label === "Line spacing" ? "Mixed paragraphs" : "Mixed", control.append(mixed)), control.value = "mixed";
      continue;
    }
    if (distinct[0] === "inherited") {
      control.value = "inherit";
      continue;
    }
    let value = distinct[0];
    if (value !== void 0) {
      if (label === "Line spacing") {
        let option = [...control.options].find((item) => item.value === value);
        option || (option = document.createElement("option"), option.value = value, option.textContent = lineSpacingLabel(value), control.append(option)), control.value = value;
        continue;
      }
      if (![...control.options].some((option) => option.value === value)) {
        let option = document.createElement("option");
        option.value = value, option.textContent = `${(Number(value) / 20).toLocaleString()} pt`, control.append(option);
      }
      control.value = value;
    }
  }
}

// src/docx/spelling.ts
function syncSpellingButton(toolbar, view) {
  toolbar?.querySelector('[aria-label="Spelling"], [data-localearialabel="Spelling"]')?.setAttribute("aria-pressed", String(view.dom.spellcheck !== false));
}

// src/docx/paragraph-toggle-sync.ts
var ALIGN_BUTTONS = [
  ["Align left", "left"],
  ["Align center", "center"],
  ["Align right", "right"],
  ["Justify", "justify"]
];
function effectiveAlignment(attrs, model, tableParagraph) {
  let { align, direction } = resolvedAttrs(attrs, model, tableParagraph);
  return align === "center" || align === "right" || align === "justify" ? align : align === "left" ? "left" : direction === "rtl" ? "right" : "left";
}
function syncParagraphToggles(toolbar, view, model) {
  let { selection, doc } = view.state, alignments = /* @__PURE__ */ new Set(), addAlignment = (attrs, pos) => alignments.add(effectiveAlignment(attrs, model, tableStyleAt(doc, pos, model)?.paragraph));
  selection.empty ? addAlignment(selection.$from.parent.attrs, selection.from) : doc.nodesBetween(selection.from, selection.to, (node, pos) => {
    node.type.name === "paragraph" && addAlignment(node.attrs, pos);
  });
  for (let [label, value] of ALIGN_BUTTONS)
    findLocalizedControl(toolbar, label)?.setAttribute(
      "aria-pressed",
      String(alignments.size === 1 && alignments.has(value))
    );
  findLocalizedControl(toolbar, "Bulleted list")?.setAttribute(
    "aria-pressed",
    String(selectionIsListKind(view, "bullet", model.numberingCatalog))
  ), findLocalizedControl(toolbar, "Numbered list")?.setAttribute(
    "aria-pressed",
    String(selectionIsListKind(view, "decimal", model.numberingCatalog))
  );
  for (let label of ["Cut", "Copy"]) {
    let button2 = findLocalizedControl(toolbar, label);
    button2 && selection.empty && (button2.disabled = true);
  }
  let cut = findLocalizedControl(toolbar, "Cut");
  cut && !view.editable && (cut.disabled = true);
}

// src/docx/contextual-tabs.ts
function selectionInTable(state) {
  let { $from } = state.selection;
  for (let depth = $from.depth; depth > 0; depth--)
    if ($from.node(depth).type.name === "table") return true;
  return false;
}
function syncContextualTabs(toolbar, state) {
  let hidden = !selectionInTable(state);
  for (let tab of TABLE_TABS)
    panelOf(toolbar, tab) && setTabHidden(toolbar, tab, "contextual", hidden);
}

// src/docx/ruler.ts
var PX_PER_INCH = 96;
function markerPositions(geometry) {
  let left = geometry.marginLeft + geometry.indentLeft;
  return {
    firstLine: left + geometry.firstLine,
    left,
    right: geometry.pageWidth - geometry.marginRight - geometry.indentRight
  };
}
function markerChange(marker2, x, geometry) {
  let snap = (px3) => Math.round(px3 / SNAP_PX) * SNAP_PX, inches = (px3) => Math.round(px3 / PX_PER_INCH * 1e3) / 1e3, positions = markerPositions(geometry);
  if (marker2 === "right") {
    let edge = geometry.pageWidth - geometry.marginRight, indent = Math.min(Math.max(snap(edge - x), 0), edge - positions.left - SNAP_PX);
    return { rightInches: inches(indent) };
  }
  if (marker2 === "left") {
    let limit = geometry.pageWidth - geometry.marginRight - geometry.indentRight - SNAP_PX, indent = Math.min(
      Math.max(snap(x - geometry.marginLeft), 0),
      limit - geometry.marginLeft
    );
    return { leftInches: inches(indent) };
  }
  let offset = snap(x - positions.left), first = Math.max(offset, -positions.left);
  return {
    special: first > 0 ? "firstLine" : first < 0 ? "hanging" : "none",
    specialInches: inches(Math.abs(first))
  };
}
var SNAP_PX = PX_PER_INCH / 16, geometries = /* @__PURE__ */ new WeakMap();
function previewGeometry(marker2, x, geometry) {
  let preview = markerChange(marker2, x, geometry), shifted = { ...geometry };
  return preview.leftInches !== void 0 && (shifted.indentLeft = preview.leftInches * PX_PER_INCH), preview.rightInches !== void 0 && (shifted.indentRight = preview.rightInches * PX_PER_INCH), preview.special && (shifted.firstLine = (preview.special === "hanging" ? -1 : 1) * (preview.specialInches ?? 0) * PX_PER_INCH), shifted;
}
function paintMarkers(ruler, geometry) {
  let positions = markerPositions(geometry);
  ruler.markers = [
    { name: "first-line", position: positions.firstLine, edge: "top" },
    { name: "left", position: positions.left },
    { name: "right", position: positions.right }
  ];
}
function createRuler(onChange) {
  defineRuler();
  let ruler = document.createElement("office-ui-ruler");
  ruler.className = "dve-ruler", ruler.label = "Ruler", ruler.labelsWithinMargins = true;
  let detail2 = (event) => event.detail, marker2 = (event) => detail2(event).name;
  return ruler.addEventListener("ruler-marker-move", (event) => {
    let geometry = geometries.get(ruler);
    geometry && paintMarkers(ruler, previewGeometry(marker2(event), detail2(event).position, geometry));
  }), ruler.addEventListener("ruler-marker-commit", (event) => {
    let geometry = geometries.get(ruler);
    geometry && onChange?.(markerChange(marker2(event), detail2(event).position, geometry));
  }), ruler.addEventListener("ruler-marker-cancel", () => onChange?.({})), ruler;
}
function updateRuler(ruler, geometry, zoom) {
  let element = ruler;
  geometries.set(ruler, geometry), element.extent = geometry.pageWidth, element.zoom = zoom, element.origin = geometry.marginLeft, element.marginStart = geometry.marginLeft, element.marginEnd = geometry.marginRight, paintMarkers(element, geometry);
}

// src/docx/ruler-sync.ts
var px = (twips2) => typeof twips2 == "number" && Number.isFinite(twips2) ? twips2 / 15 : 0;
function rulerGeometry(view, model) {
  let {
    doc,
    selection: { $from }
  } = view.state, { attrs } = doc, paragraph2 = resolvedAttrs(
    $from.parent.attrs,
    model,
    tableStyleAt(doc, $from.pos, model)?.paragraph
  ), hanging = px(paragraph2.hangingTwips);
  return {
    pageWidth: Number(attrs.pageWidth) || 816,
    marginLeft: Number(attrs.marginLeft) || 0,
    marginRight: Number(attrs.marginRight) || 0,
    indentLeft: px(paragraph2.indentStartTwips ?? paragraph2.indentLeftTwips),
    indentRight: px(paragraph2.indentEndTwips ?? paragraph2.indentRightTwips),
    firstLine: hanging ? -hanging : px(paragraph2.firstLineTwips)
  };
}
function syncRuler(toolbar, view, model) {
  let frame = toolbar.parentElement, ruler = frame?.querySelector(".dve-ruler");
  if (!ruler) return;
  let paper = frame?.querySelector(".dve-paper"), zoom = Number(paper?.style.getPropertyValue("--dve-zoom")) || 1;
  updateRuler(ruler, rulerGeometry(view, model), zoom);
}

// src/docx/revision-policy.ts
function resolveRevisionPolicy(policy) {
  return { accept: policy?.accept ?? "any", reject: policy?.reject ?? "any" };
}
function revisionRuleAllows(rule, changeAuthor, currentAuthor) {
  return rule === "any" || rule === "own" && changeAuthor === currentAuthor;
}
function revisionRuleFilter(rule, filter, currentAuthor) {
  if (rule === "none") return;
  if (rule === "any") return filter;
  let authors = filter.authors ? filter.authors.filter((author) => author === currentAuthor) : [currentAuthor];
  return { ...filter, authors };
}
function revisionPolicyAllows(rule, range, doc, currentAuthor) {
  return !range || !revisionRuleAllows(rule, range.author, currentAuthor) ? false : rule !== "own" || otherChangeAuthorsInRow(doc, range).every((author) => author === currentAuthor);
}

// src/docx/editor-controls.ts
var READ_ONLY_ACTIONS = /* @__PURE__ */ new Set([
  "Find and replace",
  "Zoom",
  "Show hidden text",
  "Page thumbnails",
  "Navigation pane",
  "Layout view",
  "Show Level",
  "Print",
  "Copy",
  "Help",
  "Select all",
  "Show paragraph marks",
  "Zoom to 100%",
  "Page width",
  "One page",
  "Word count",
  "Spelling",
  "Read aloud",
  "Gridlines",
  "Ruler",
  "Comments"
]), ribbonActions = /* @__PURE__ */ new WeakMap();
function ribbonAction(button2) {
  let source = button2.dataset.action;
  if (source === void 0) return;
  let cached = ribbonActions.get(button2);
  if (cached?.source === source) return cached.action;
  let action = JSON.parse(source);
  return ribbonActions.set(button2, { source, action }), action;
}
function refreshEditorControls(toolbar, view, model, readOnly, collaboration, locale, language, printPageStatus, commentsOpen = false, canEditComments = !readOnly && !collaboration, canAuthorStyles = !readOnly && !collaboration && !model.protection?.enforced, printLayout = false, revisions = {
  policy: { accept: "any", reject: "any" },
  author: ""
}) {
  if (toolbar?.querySelectorAll(
    ".ribbon-group :is(button, input, select):not([data-table-command])"
  ).forEach((control) => {
    let label = control.dataset.localearialabel ?? control.getAttribute("aria-label"), disabled = control.hasAttribute("data-unavailable") || readOnly && !READ_ONLY_ACTIONS.has(label ?? "");
    control.disabled !== disabled && (control.disabled = disabled);
  }), !view) return;
  let { state } = view;
  if (toolbar) {
    syncMultilingualControls(toolbar, state), syncStylePicker(toolbar, view, model, locale, canAuthorStyles), syncCharacterStylePicker(toolbar, view, model, locale), syncFormatControls(toolbar, state);
    for (let button2 of toolbar.querySelectorAll("button[data-action]")) {
      let action = ribbonAction(button2);
      if (action) {
        if (action.type === "comments" && action.key === "add" && (button2.disabled = readOnly || !canEditComments || !view.editable, button2.disabled ? button2.setAttribute(
          "aria-description",
          translate(locale, "Not available in this editor")
        ) : button2.removeAttribute("aria-description")), action.type === "tableEdit") {
          button2.disabled = readOnly || !!collaboration || !canExecuteTableCommand(view, action.key);
          let reason = button2.disabled && tableCommandUnavailableReason(action.key);
          reason ? button2.setAttribute("aria-description", translate(locale, reason)) : button2.removeAttribute("aria-description");
        }
        action.type === "formatDialog" && action.kind === "tableProperties" && (button2.disabled = readOnly || !tablePropertiesContext(state)), action.type === "formatDialog" && action.kind === "splitCells" && (button2.disabled = readOnly || !!collaboration || !canExecuteTableCommand(view, "splitCell")), action.type === "formatDialog" && action.kind === "deleteCells" && (button2.disabled = readOnly || !!collaboration || !["deleteCellsLeft", "deleteCellsUp", "deleteRow", "deleteColumn"].some(
          (command) => canExecuteTableCommand(view, command)
        )), action.type === "formatDialog" && action.kind === "insertCells" && (button2.disabled = readOnly || !!collaboration || !["insertCellsRight", "insertCellsDown", "rowBefore", "columnBefore"].some(
          (command) => canExecuteTableCommand(view, command)
        ));
      }
    }
    syncFontControls(toolbar, state), syncParagraphControls(toolbar, state), syncSpellingButton(toolbar, view), syncIndentInputs(toolbar, state), syncParagraphToggles(toolbar, view, model), syncContextualTabs(toolbar, state), syncShapeFormat(toolbar, state, view.editable && !readOnly), syncPictureFormat(toolbar, state, view.editable && !readOnly, locale), syncArrange(toolbar, state, view.editable && !readOnly, locale, printLayout), syncChartDesign(toolbar, state, view.editable && !readOnly, model.theme), syncRuler(toolbar, view, model);
    let trackButton = findLocalizedControl(toolbar, "Track changes");
    trackButton?.setAttribute("aria-pressed", String(!!model.trackChanges)), findLocalizedControl(toolbar, "Comments")?.setAttribute("aria-pressed", String(commentsOpen));
    let atCursor = changeAtCursor(view), may = (mode) => revisionPolicyAllows(revisions.policy[mode], atCursor, view.state.doc, revisions.author), anyChange = hasAnyChange(view), acceptAny = anyChange && revisions.policy.accept !== "none", rejectAny = anyChange && revisions.policy.reject !== "none", hasComments = hasCommentAnchors(view);
    for (let [label, enabled] of [
      ["Accept", may("accept")],
      ["Reject", may("reject")],
      ["Accept all", acceptAny],
      ["Reject all", rejectAny],
      ["Accept options", acceptAny],
      ["Reject options", rejectAny],
      ["Previous change", anyChange],
      ["Next change", anyChange],
      ["Delete comment", canEditComments && commentIdsAtSelection(view).length > 0],
      ["Previous comment", hasComments],
      ["Next comment", hasComments],
      [
        "Format picture",
        state.selection instanceof NodeSelection && state.selection.node.type.name === "image"
      ]
    ]) {
      let control = findLocalizedControl(toolbar, label);
      control && (control.disabled = readOnly || !enabled);
    }
    forcesTrackChanges(model.protection) && trackButton?.setAttribute("aria-pressed", "true"), syncProtectionControls(toolbar, model.protection, locale);
  }
  let words = documentWordCount(state.doc, language || void 0);
  return { pageText: printPageStatus ? formatPageStatus(locale, printPageStatus.current, printPageStatus.total) : formatPageStatus(locale, 1, 1), wordText: formatWordCount(locale, words) };
}
var incomingModels = /* @__PURE__ */ new WeakMap(), modelForAcceptedEdit = (transaction) => incomingModels.get(transaction);
function sameAttr(left, right) {
  if (left === right) return true;
  if (!left || !right || typeof left != "object" || typeof right != "object")
    return sameJson(left, right);
  let a = Object.entries(left), b = right;
  return a.length === Object.keys(b).length && a.every(([key3, value]) => b[key3] === value) ? true : sameJson(left, right);
}
function gapsBetween(a, b) {
  let blocks = [];
  a.forEach((node, from) => blocks.push({ node, from, to: from + node.nodeSize }));
  let gaps = [], next = 0, fromA = 0, fromB = 0;
  b.forEach((node, from) => {
    let match = next;
    for (; match < blocks.length && !blocks[match].node.eq(node); ) match++;
    let kept = blocks[match];
    kept && ((kept.from > fromA || from > fromB) && gaps.push({ fromA, toA: kept.from, fromB, toB: from }), next = match + 1, fromA = kept.to, fromB = from + node.nodeSize);
  });
  let [endA, endB] = [a.content.size, b.content.size];
  return (endA > fromA || endB > fromB) && gaps.push({ fromA, toA: endA, fromB, toB: endB }), gaps;
}
function replaceGap(tr, a, b, gap) {
  let left = a.slice(gap.fromA, gap.toA).content, right = b.slice(gap.fromB, gap.toB).content, start2 = left.findDiffStart(right);
  if (start2 === null) return;
  let { a: endA, b: endB } = left.findDiffEnd(right), overlap = start2 - Math.min(endA, endB);
  overlap > 0 && (endA += overlap, endB += overlap), tr.replace(gap.fromA + start2, gap.fromA + endA, b.slice(gap.fromB + start2, gap.fromB + endB));
}
function editTo(state, next) {
  let { doc } = state, tr = state.tr;
  for (let gap of gapsBetween(doc, next).reverse()) replaceGap(tr, doc, next, gap);
  tr.doc.content.eq(next.content) || (tr = state.tr.replaceWith(0, doc.content.size, next.content));
  for (let [name, value] of Object.entries(next.attrs))
    sameAttr(doc.attrs[name], value) || tr.setDocAttribute(name, value);
  return tr;
}
function applyModelEdit(core, model) {
  let view = core.view, before = view.state.doc, tr = editTo(view.state, modelToDoc(model));
  return tr.docChanged ? (incomingModels.set(tr, model), view.dispatch(
    tr.setMeta("addToHistory", false).setMeta(CONTROL_EDIT_META, true).setMeta(trackChangesPluginKey, { tracked: true, replay: true })
  ), view.state.doc !== before) : (model !== core.model && (core.model = model, core.markEditedOutsideBody()), true);
}
var CollaborationSession = class {
  constructor(element, getView) {
    this.element = element;
    this.getView = getView;
  }
  element;
  getView;
  client;
  yjs;
  presence;
  ids;
  /** Called after a Yjs binding starts (with its session) or stops (undefined). */
  onYjsChange;
  sendScheduled = false;
  get active() {
    return !!(this.client || this.yjs);
  }
  start(config) {
    if (this.active) throw new Error("Stop the current collaboration session first.");
    let stack = docxCollaborationStack();
    this.client = new stack.CollaborationClient(config), this.presence = new stack.EditorPresence(config, this.element, this.getView), this.ids = createCollaborationIdGenerator(config.clientId);
  }
  startYjs(session, doc, options) {
    if (this.active) throw new Error("Stop the current collaboration session first.");
    this.yjs = new (docxCollaborationStack()).WordYjsCollaboration(session, doc, options), session.awareness.setLocalStateField("user", {
      name: session.identity.userName,
      color: session.identity.userColor
    }), this.ids = createCollaborationIdGenerator(String(session.clientId)), this.onYjsChange?.(session);
  }
  stop() {
    let hadYjs = !!this.yjs;
    this.yjs?.destroy(), this.yjs = void 0, this.client = void 0, this.presence?.leave(), this.presence = void 0, this.ids = void 0, hadYjs && this.onYjsChange?.(void 0);
  }
  /** Coalesces pending steps into one `collaboration-send` event per microtask. */
  scheduleSend(pending) {
    !this.client || this.sendScheduled || (this.sendScheduled = true, queueMicrotask(() => {
      if (this.sendScheduled = false, !this.element.isConnected) return;
      let batch = pending();
      batch && emit(this.element, "collaboration-send", batch);
    }));
  }
};

// src/docx/header-footer-link.ts
function effectiveHeaderFooter(model, index, kind, slot2) {
  for (let i = index; i >= 0; i--) {
    let content = model.sections?.[i]?.[kind]?.[slot2];
    if (content) return content;
  }
}
function effectiveSlots(model, index, kind) {
  return Object.fromEntries(
    ["default", "first", "even"].flatMap((slot2) => {
      let content = effectiveHeaderFooter(model, index, kind, slot2);
      return content ? [[slot2, content]] : [];
    })
  );
}
function withHeaderFooterLink(model, index, kind, slot2, linked) {
  if (index < 1 || !model.sections?.[index]) return model;
  let own = model.sections[index][kind]?.[slot2];
  if (linked === !own) return model;
  let content = effectiveHeaderFooter(model, index, kind, slot2), copy = {
    partName: nextPartName(model, kind),
    ...content?.partName ? { sourcePartName: content.sourcePartName ?? content.partName } : {},
    blocks: content ? structuredClone(content.blocks) : [{ type: "paragraph", id: newHeaderFooterId(), runs: [] }]
  };
  return {
    ...model,
    sections: model.sections.map((section3, i) => {
      if (i !== index) return section3;
      let slots = { ...section3[kind] };
      return linked ? delete slots[slot2] : slots[slot2] = copy, { ...section3, [kind]: slots };
    })
  };
}

// src/docx/header-footer-view.ts
function slot(root, labelText, content, name, model, pictureUrl2) {
  if (!content || !content.blocks.length) return;
  let wrap = document.createElement("div");
  wrap.className = "dve-header-footer-slot", wrap.dataset.slot = name;
  let label = document.createElement("div");
  label.className = "dve-header-footer-label", label.textContent = labelText, label.dataset.localeAriaLabel = labelText;
  let body = document.createElement("div");
  body.className = "dve-header-footer-body", body.append(renderStoryPreview(content.blocks, model, "all", pictureUrl2)), wrap.append(label, body), root.append(wrap);
}
function buildSlotsElement(slots, kind, locale, model, pictureUrl2) {
  if (!slots || !slots.default && !slots.first && !slots.even) return null;
  let root = document.createElement("section");
  return root.className = `dve-${kind}`, root.setAttribute("contenteditable", "false"), root.dataset.localeAriaLabel = kind === "header" ? "Header" : "Footer", root.setAttribute("aria-label", translateUiText(root, kind === "header" ? "Header" : "Footer")), slot(
    root,
    translateUiText(root, kind === "header" ? "First page header" : "First page footer"),
    slots.first,
    "first",
    model,
    pictureUrl2
  ), slot(
    root,
    translateUiText(root, kind === "header" ? "Even page header" : "Even page footer"),
    slots.even,
    "even",
    model,
    pictureUrl2
  ), slot(
    root,
    translateUiText(root, kind === "header" ? "Header" : "Footer"),
    slots.default,
    "default",
    model,
    pictureUrl2
  ), root.dataset.editorLocale = locale, root;
}
function buildHeaderElement(model, locale, sectionIndex = 0, pictureUrl2) {
  return buildSlotsElement(
    effectiveSlots(model, sectionIndex, "headers"),
    "header",
    locale,
    model,
    pictureUrl2
  );
}
function buildFooterElement(model, locale, sectionIndex = 0, pictureUrl2) {
  return buildSlotsElement(
    effectiveSlots(model, sectionIndex, "footers"),
    "footer",
    locale,
    model,
    pictureUrl2
  );
}

// src/docx/review-story-previews.ts
function refreshStoryPreviews(model, sectionIndex, elements, mode, pictureUrl2) {
  let refresh = (body, blocks) => {
    !body || !blocks || body.querySelector(".ProseMirror") || body.replaceChildren(renderStoryPreview(blocks, model, mode, pictureUrl2));
  };
  for (let kind of ["headers", "footers"])
    for (let slot2 of elements[kind]?.querySelectorAll("[data-slot]") ?? [])
      refresh(
        slot2.querySelector(".dve-header-footer-body"),
        effectiveHeaderFooter(model, sectionIndex, kind, slot2.dataset.slot)?.blocks
      );
  for (let item of elements.notes?.querySelectorAll("[data-docx-note-id]") ?? []) {
    let notes = item.dataset.docxNoteKind === "endnote" ? model.endnotes : model.footnotes;
    refresh(
      item.querySelector(".dve-note-body"),
      notes?.find((note) => note.id === item.dataset.docxNoteId)?.blocks
    );
  }
}
function attachHeaderFooterEditing(root, options) {
  for (let slot2 of root.querySelectorAll(".dve-header-footer-slot")) {
    let name = slot2.dataset.slot, body = slot2.querySelector(".dve-header-footer-body");
    !name || !body || (slot2.title = translateUiText(root, "Double-click to edit"), slot2.addEventListener("dblclick", () => {
      if (!options.editable() || slot2.classList.contains("dve-header-footer-editing")) return;
      let content = options.content(name);
      content && openEditor(slot2, body, name, content, options);
    }));
  }
}
function openBlocksEditor(container, body, blocks, change, options = {}) {
  let model = { ...createDocument(), blocks: structuredClone(blocks) }, paste = new PasteController(), host = document.createElement("div");
  host.className = "dve-header-footer-editor", body.replaceChildren(host), container.classList.add("dve-header-footer-editing");
  let view = new EditorView(host, {
    state: EditorState.create({
      doc: modelToDoc(model),
      plugins: [
        history(),
        browserClickCountPlugin(),
        keyboardCaretPlugin(),
        wordPastePlugin(
          () => options.contextModel?.() ?? model,
          () => paste.option === "merge" ? "merge" : "source",
          () => paste.payload?.pictures
        ),
        pasteOptionsPlugin(paste),
        ...options.history ? [
          keymap({
            "Mod-z": () => options.history("undo"),
            "Mod-y": () => options.history("redo"),
            "Mod-Shift-z": () => options.history("redo")
          })
        ] : [],
        ...options.plugins ?? [],
        positionalTabInputPlugin(),
        editorKeymap(() => {
        })
      ]
    }),
    ...options.nodeViews ? { nodeViews: options.nodeViews } : {},
    dispatchTransaction(transaction) {
      let applied = view.state.apply(transaction), repaired = assignMissingParagraphIds(applied);
      view.updateState(repaired ? applied.apply(repaired) : applied), transaction.docChanged && (model = docToModel(view.state.doc, model), change(structuredClone(model.blocks)));
    }
  }), close2 = () => {
    container.classList.contains("dve-header-footer-editing") && (container.classList.remove("dve-header-footer-editing"), options.deactivate?.(view), view.destroy(), body.replaceChildren(
      renderStoryPreview(
        model.blocks,
        options.contextModel?.(),
        options.reviewDisplayMode?.(),
        options.pictureUrl
      )
    ));
  };
  host.addEventListener("keydown", (event) => {
    event.key === "Escape" && close2();
  }), host.addEventListener("focusout", (event) => {
    let next = event.relatedTarget, keepOpen = (options.keepOpenWithin?.() ?? []).some((element) => element?.contains(next));
    !host.contains(next) && !keepOpen && close2();
  }), options.activate?.(view), options.registerClose?.(close2), focusView(view);
}
function openEditor(slot2, body, name, content, options) {
  openBlocksEditor(
    slot2,
    body,
    content.blocks,
    (blocks) => options.change(name, blocks),
    options.editor
  );
}
function noteList(notes, kind, numFmt, blocks, model, pictureUrl2) {
  let order = numberNotesInOrder(blocks, kind), numbered = notes.map((note, index) => ({ note, number: order.get(note.id) ?? order.size + index + 1 })).sort((a, b) => a.number - b.number), list = document.createElement("ol");
  list.className = `dve-note-list dve-note-list-${kind}`;
  for (let { note, number: number2 } of numbered) {
    let item = document.createElement("li");
    item.dataset.docxNoteId = note.id, item.dataset.docxNoteKind = kind, item.value = number2;
    let marker2 = document.createElement("span");
    marker2.className = "dve-note-marker", marker2.textContent = `${formatNoteNumber(number2, numFmt)}. `;
    let body = document.createElement("div");
    body.className = "dve-note-body", body.append(renderStoryPreview(note.blocks, model, "all", pictureUrl2)), item.append(marker2, body), list.append(item);
  }
  return list;
}
function section2(label, notes, kind, numFmt, blocks, locale, model, pictureUrl2) {
  if (!notes?.length) return null;
  let root = document.createElement("section");
  root.className = `dve-notes dve-notes-${kind}`, root.setAttribute("contenteditable", "false"), root.dataset.editorLocale = locale, root.dataset.localeAriaLabel = label, root.setAttribute("aria-label", translateUiText(root, label));
  let heading2 = document.createElement("h2");
  return heading2.className = "dve-notes-heading", heading2.textContent = translateUiText(root, label), heading2.dataset.localeAriaLabel = label, root.append(heading2, noteList(notes, kind, numFmt, blocks, model, pictureUrl2)), root;
}
function buildNotesElement(model, locale, pictureUrl2) {
  let footnotes = section2(
    "Footnotes",
    model.footnotes,
    "footnote",
    model.footnoteNumFmt,
    model.blocks,
    locale,
    model,
    pictureUrl2
  ), endnotes = section2(
    "Endnotes",
    model.endnotes,
    "endnote",
    model.endnoteNumFmt,
    model.blocks,
    locale,
    model,
    pictureUrl2
  );
  if (!footnotes && !endnotes) return null;
  let root = document.createElement("div");
  return root.className = "dve-notes-container", footnotes && root.append(footnotes), endnotes && root.append(endnotes), root;
}

// src/docx/note-editor.ts
function withoutMark(blocks) {
  let [first, ...rest] = blocks;
  if (first?.type !== "paragraph" || !first.runs[0]?.noteMark) return { editable: blocks };
  let [mark2, ...runs] = first.runs;
  return {
    editable: [{ ...first, runs: runs.length ? runs : [{ text: "" }] }, ...rest],
    mark: mark2
  };
}
function withMark(blocks, mark2) {
  let [first, ...rest] = blocks;
  return !mark2 || first?.type !== "paragraph" ? blocks : [{ ...first, runs: [mark2, ...first.runs] }, ...rest];
}
function attachNoteEditing(root, options) {
  for (let item of root.querySelectorAll("li[data-docx-note-id]")) {
    let id = item.dataset.docxNoteId, kind = item.dataset.docxNoteKind;
    if (kind !== "footnote" && kind !== "endnote") continue;
    let body = item.querySelector(".dve-note-body");
    body && (item.title = translateUiText(root, "Double-click to edit"), item.addEventListener("dblclick", () => {
      if (!options.editable() || item.classList.contains("dve-header-footer-editing")) return;
      let note = options.note(kind, id);
      if (!note) return;
      let { editable: editable2, mark: mark2 } = withoutMark(note.blocks);
      openBlocksEditor(
        item,
        body,
        editable2,
        (blocks) => options.change(kind, id, withMark(blocks, mark2)),
        options.editor
      );
    }));
  }
}
function storyPreview(model, context) {
  return !context || !model.sections || effectiveHeaderFooter(model, context.index, context.kind, context.slot) ? model : {
    ...model,
    sections: model.sections.map(
      (section3, i) => i !== context.index ? section3 : {
        ...section3,
        [context.kind]: {
          ...section3[context.kind],
          [context.slot]: {
            blocks: [{ type: "paragraph", id: newHeaderFooterId(), runs: [] }]
          }
        }
      }
    )
  };
}
function selectSectionStart(view, model, index) {
  let end3 = model.sections?.[index - 1]?.endsAtBlockId, block = end3 ? model.blocks.findIndex((block2) => block2.id === end3) + 1 : 0, position = 0;
  for (let i = 0; i < block && i < view.state.doc.childCount; i++)
    position += view.state.doc.child(i).nodeSize;
  view.dispatch(
    view.state.tr.setSelection(
      TextSelection.near(
        view.state.doc.resolve(Math.min(position + 1, view.state.doc.content.size))
      )
    ).scrollIntoView()
  );
}
function notesTransaction(state, model, kind, blocks) {
  let tr = state.tr;
  return writeNotes(tr, model, kind, blocks), tr;
}
function writeNotes(tr, model, kind, blocks) {
  let replace = (notes) => notes.map((note) => {
    let next2 = blocks.get(note.id);
    return next2 ? { ...note, blocks: structuredClone(next2) } : note;
  }), key3 = kind === "footnote" ? "footnotes" : "endnotes", next = { ...model, ...model[key3] && { [key3]: replace(model[key3]) } };
  return tr.step(new NotePartsStep(notePartsJson(next))), next;
}
function headerFooterTransaction(state, source, kind, slot2, sectionIndex, blocks) {
  let tr = state.tr;
  return writeHeaderFooter(tr, source, kind, slot2, sectionIndex, blocks), tr;
}
function writeHeaderFooter(tr, source, kind, slot2, sectionIndex, blocks) {
  let model = source;
  effectiveHeaderFooter(model, sectionIndex, kind, slot2) || (model = withBlankHeaderFooter(model, kind, newHeaderFooterId, sectionIndex, slot2));
  let edited = effectiveHeaderFooter(model, sectionIndex, kind, slot2), sections = (model.sections ?? []).map((section3) => {
    let slots = { ...section3[kind] };
    for (let [name, content] of Object.entries(slots))
      (content === edited || edited.partName && content?.partName === edited.partName) && (slots[name] = { ...content, blocks: structuredClone(blocks) });
    return { ...section3, [kind]: slots };
  }), layout = sectionLayoutJson(sections);
  return layout !== tr.doc.attrs.sections && tr.setDocAttribute("sections", layout), !!model.evenAndOddHeaders !== tr.doc.attrs.evenAndOddHeaders && tr.setDocAttribute("evenAndOddHeaders", !!model.evenAndOddHeaders), tr.step(new SectionPartsStep(sectionPartsJson(sections))), { ...model, sections };
}
function headerFooterStoryKey(model, kind, slot2, sectionIndex) {
  let sections = model.sections ?? [], owner = sectionIndex;
  for (; owner > 0 && !sections[owner]?.[kind]?.[slot2]; ) owner--;
  let partName = sections[owner]?.[kind]?.[slot2]?.partName, first = partName ? sections.findIndex((section3) => section3[kind]?.[slot2]?.partName === partName) : -1;
  return first >= 0 && first < owner && (owner = first), `${kind === "headers" ? "header" : "footer"}:${owner}:${slot2}`;
}

// src/docx/parts-controller.ts
var PartsController = class {
  constructor(host) {
    this.host = host;
  }
  host;
  headerEl;
  footerEl;
  notesEl;
  active;
  activeNote;
  closeActive;
  headerContext;
  shownSection = 0;
  renderingContext;
  reviewMode = () => this.host.reviewDisplayMode?.() ?? "all";
  /** Story previews show pictures from the body's media cache, so they share its URLs. */
  pictureUrl = (partName, contentType) => this.host.images().urlFor(partName, contentType);
  /** Whether the previews repaint when the media cache refreshes (pictures arriving late). */
  watchingMedia = false;
  /** Refresh appearance in place, retaining the active story's selection and history. */
  refreshReviewDisplay() {
    this.active?.dispatch(this.active.state.tr.setMeta("addToHistory", false)), this.repaintPreviews();
  }
  /** Re-renders the read-only previews (not an open story editor) from the current document. */
  repaintPreviews() {
    refreshStoryPreviews(
      this.host.model(),
      this.shownSection,
      { headers: this.headerEl, footers: this.footerEl, notes: this.notesEl },
      this.reviewMode(),
      this.pictureUrl
    );
  }
  /** The in-place header/footer/note editor currently open, which the ribbon then targets. */
  activeView() {
    return this.active;
  }
  /** Page-number insertion follows the first/even/default story currently being edited. */
  activeHeaderFooterSlot() {
    return this.headerContext?.slot;
  }
  headerFooterContext() {
    return this.headerContext ? { ...this.headerContext, index: this.shownSection } : this.renderingContext;
  }
  /**
   * Edits a header or footer in place on a Print Layout page: `container` is that page's element.
   * The ribbon then targets it (Header & Footer tab) until it closes, which calls `closed`.
   */
  editOnPage(story) {
    if (!this.host.view()?.editable || !this.host.canEditOutsideBody()) return false;
    this.closeActive?.(), this.shownSection = story.sectionIndex;
    let base = this.editorOptions(true);
    return openBlocksEditor(
      story.container,
      story.container,
      story.blocks,
      (blocks) => this.updateHeaderFooter(story.kind, story.slot, blocks),
      {
        ...base,
        activate: (view) => {
          base.activate?.(view), this.headerContext = { kind: story.kind, slot: story.slot }, this.host.refreshControls?.();
        },
        deactivate: (view) => {
          base.deactivate?.(view), story.closed();
        }
      }
    ), true;
  }
  /**
   * Edits a footnote or endnote in place on a Print Layout page: `container` is the element the
   * note is drawn in. The ribbon targets the note until it closes (Escape, or focus leaving), which
   * calls `closed`. `opened` receives the editor so the caller can place the caret.
   */
  editNoteOnPage(story) {
    if (!this.host.view()?.editable || !this.host.canEditOutsideBody()) return false;
    let model = this.host.model(), note = (story.kind === "footnote" ? model.footnotes : model.endnotes)?.find((item) => item.id === story.id);
    if (!note) return false;
    this.closeActive?.();
    let { editable: editable2, mark: mark2 } = withoutMark(note.blocks), base = this.editorOptions();
    return openBlocksEditor(
      story.container,
      story.container,
      editable2,
      (blocks) => this.updateNote(story.kind, story.id, withMark(blocks, mark2)),
      {
        ...base,
        activate: (view) => {
          base.activate?.(view), this.activeNote = { kind: story.kind, id: story.id }, story.opened?.(view);
        },
        deactivate: (view) => {
          base.deactivate?.(view), story.closed();
        }
      }
    ), true;
  }
  /** Closes the open header, footer or note editor, leaving the body focused unless told not to. */
  closeOpenStory(focusBody = true) {
    this.closeActive?.(), focusBody && this.host.view()?.focus();
  }
  closeHeaderFooter(canvas, paper) {
    this.closeActive?.(), this.render(canvas, paper), this.host.view()?.focus();
  }
  navigate(target, canvas, paper) {
    let context = this.headerContext, view = this.host.view();
    if (!context || !view) return;
    let index = this.shownSection + (target === "previous" ? -1 : target === "next" ? 1 : 0);
    index < 0 || index >= (this.host.model().sections?.length ?? 0) || (this.shownSection = index, this.headerContext = {
      ...context,
      kind: target === "header" ? "headers" : target === "footer" ? "footers" : context.kind
    }, selectSectionStart(view, this.host.model(), index), this.render(canvas, paper, true));
  }
  toggleLink() {
    let context = this.headerContext, view = this.host.view();
    if (!context || !view?.editable || !this.host.canEditOutsideBody()) return;
    let model = this.host.model(), linked = !model.sections?.[this.shownSection]?.[context.kind]?.[context.slot], next = withHeaderFooterLink(
      model,
      this.shownSection,
      context.kind,
      context.slot,
      !linked
    );
    next !== model && view.dispatch(
      closeHistory(view.state.tr).setDocAttribute(
        "sectionParts",
        sectionPartsJson(next.sections)
      )
    );
  }
  editorOptions(header = false) {
    return {
      contextModel: () => this.host.model(),
      reviewDisplayMode: this.reviewMode,
      pictureUrl: this.pictureUrl,
      nodeViews: {
        image: imageNodeView(this.host.images(), {
          theme: () => this.host.model().theme,
          model: () => this.host.model()
        })
      },
      plugins: [
        ...this.host.plugins(),
        protectionPlugin(this.host),
        // Typing in a header, footer or note is recorded like typing in the body, as in Word.
        trackChangesPlugin(
          () => this.host.reviewAuthor?.() ?? "Author",
          () => this.host.tracksChanges?.() ?? false,
          this.host.revisionIds?.(),
          () => this.host.forcesTracking?.() ?? false
        ),
        reviewDisplayPlugin(this.reviewMode),
        reviewRunMarksPlugin(this.reviewMode),
        runStylesPlugin(() => this.host.model(), this.reviewMode),
        paragraphStylesPlugin(
          () => this.host.model(),
          this.reviewMode,
          (partName, contentType) => this.host.images().urlFor(partName, contentType)
        )
      ],
      keepOpenWithin: () => this.host.keepOpenWithin(),
      activate: (view) => {
        this.active = view, header && this.host.view()?.dispatch(closeHistory(this.host.view().state.tr));
      },
      deactivate: (view) => {
        this.active === view && (this.active = void 0, this.activeNote = void 0, this.closeActive = void 0), header && (this.headerContext = void 0, this.host.view()?.dispatch(closeHistory(this.host.view().state.tr)), this.host.refreshControls?.());
      },
      registerClose: (close2) => {
        this.closeActive = close2;
      },
      ...header ? { history: (key3) => this.runHistory(key3) } : {}
    };
  }
  /** Header/footer typing and insertion use the body history; notes retain their local stack. */
  runHistory(key3) {
    let view = this.host.view();
    return !!view?.editable && (key3 === "undo" ? undo : redo)(view.state, view.dispatch);
  }
  usesBodyHistory() {
    return !!this.headerContext;
  }
  syncSection(canvas, paper) {
    !this.active && this.shownSection !== (this.host.sectionIndex?.() ?? 0) && this.render(canvas, paper);
  }
  /** Rebuilds the header/footer/note previews and wires in-place editing. */
  render(canvas, paper, keepEditor = false) {
    if (!canvas || !paper) return;
    this.watchingMedia || (this.watchingMedia = true, this.host.images().onChange(() => this.repaintPreviews()));
    let context = keepEditor ? this.headerContext : void 0, selection = context ? this.active?.state.selection : void 0;
    context || (this.shownSection = this.host.sectionIndex?.() ?? 0), this.renderingContext = context ? { ...context, index: this.shownSection } : void 0, this.closeActive?.(), this.headerEl?.remove(), this.footerEl?.remove(), this.notesEl?.remove();
    let model = storyPreview(this.host.model(), this.renderingContext), locale = this.host.locale();
    this.headerEl = buildHeaderElement(model, locale, this.shownSection, this.pictureUrl) ?? void 0, this.footerEl = buildFooterElement(model, locale, this.shownSection, this.pictureUrl) ?? void 0, this.notesEl = buildNotesElement(model, locale, this.pictureUrl) ?? void 0;
    let editable2 = () => this.host.canEditOutsideBody();
    for (let [element, kind] of [
      [this.headerEl, "headers"],
      [this.footerEl, "footers"]
    ])
      element && attachHeaderFooterEditing(element, {
        content: (slot2) => effectiveHeaderFooter(this.host.model(), this.shownSection, kind, slot2) ?? effectiveHeaderFooter(model, this.shownSection, kind, slot2),
        change: (slot2, blocks) => this.updateHeaderFooter(kind, slot2, blocks),
        editable: editable2,
        editor: {
          ...this.editorOptions(true),
          activate: (view) => {
            this.editorOptions(true).activate?.(view);
            let slot2 = view.dom.closest("[data-slot]")?.dataset.slot;
            this.headerContext = { kind, slot: slot2 }, this.host.refreshControls?.();
          }
        }
      });
    if (this.notesEl && attachNoteEditing(this.notesEl, {
      note: (kind, id) => this.host.model()[kind === "footnote" ? "footnotes" : "endnotes"]?.find(
        (note) => note.id === id
      ),
      change: (kind, id, blocks) => this.updateNote(kind, id, blocks),
      editable: editable2,
      editor: {
        ...this.editorOptions(),
        activate: (view) => {
          this.editorOptions().activate?.(view);
          let item = view.dom.closest("li[data-docx-note-id]"), kind = item?.dataset.docxNoteKind;
          item && (kind === "footnote" || kind === "endnote") && (this.activeNote = { kind, id: item.dataset.docxNoteId ?? "" });
        }
      }
    }), this.headerEl && canvas.insertBefore(this.headerEl, paper), this.footerEl && canvas.insertBefore(this.footerEl, paper.nextSibling), this.notesEl && canvas.insertBefore(this.notesEl, (this.footerEl ?? paper).nextSibling), context)
      if ((context.kind === "headers" ? this.headerEl : this.footerEl)?.querySelector(`[data-slot="${context.slot}"]`)?.dispatchEvent(new MouseEvent("dblclick", { bubbles: true })), this.active && selection) {
        let size = this.active.state.doc.content.size;
        this.active.dispatch(
          this.active.state.tr.setSelection(
            TextSelection.near(this.active.state.doc.resolve(Math.min(selection.from, size)))
          )
        );
      } else this.host.view()?.focus();
    this.refreshReviewDisplay(), this.renderingContext = void 0, this.host.refreshControls?.();
  }
  /** Inserts a footnote or endnote reference at the selection and opens the new note for typing. */
  insertNote(kind, canvas, paper) {
    let view = this.host.view();
    if (!view?.editable || !this.host.canEditOutsideBody()) return;
    let { id } = insertNote(view, this.host.model(), kind);
    this.render(canvas, paper);
    let item = this.notesEl?.querySelector(
      `.dve-notes-${kind} li[data-docx-note-id="${id}"]`
    );
    item?.scrollIntoView?.({ block: "center" }), item?.dispatchEvent(new MouseEvent("dblclick", { bubbles: true })), this.host.edited();
  }
  /** References > Convert Notes, or Convert to Endnote/Footnote on one note's reference. */
  convertNotes(selection) {
    let view = this.host.view();
    if (!view?.editable || !this.host.canEditOutsideBody()) return;
    this.closeActive?.();
    let saved = this.host.savedModel?.(), ids = (notes) => (notes ?? []).map((note) => note.id), plan = convertNotesInView(view, this.host.model(), selection, {
      footnote: ids(saved?.footnotes),
      endnote: ids(saved?.endnotes)
    });
    plan.moved.size && this.host.edited(), plan.skipped.length && this.host.reportError(
      new Error(
        `${plan.skipped.length} note(s) hold charts, shapes or floating pictures and were not converted.`
      )
    );
  }
  /** Replaces one footnote's or endnote's blocks. */
  updateNote(kind, id, blocks) {
    let view = this.host.view();
    if (!view?.editable || !this.host.canEditOutsideBody()) return;
    let tr = notesTransaction(view.state, this.host.model(), kind, /* @__PURE__ */ new Map([[id, blocks]]));
    view.dispatch(tr.setMeta(HEADER_FOOTER_INPUT, true));
  }
  /** Applies header/footer edits to every section slot that shares the edited part. */
  updateHeaderFooter(kind, slot2, blocks) {
    let view = this.host.view();
    if (!view?.editable || !this.host.canEditOutsideBody()) return;
    let model = this.host.model(), tr = headerFooterTransaction(view.state, model, kind, slot2, this.shownSection, blocks);
    view.dispatch(tr.setMeta(HEADER_FOOTER_INPUT, true));
  }
  /** The footnote or endnote whose text editor is open, or undefined. */
  activeNoteStory() {
    if (!(!this.active || this.headerContext))
      return this.activeNote;
  }
  /** The story key (`findStoryKey`) of the open header, footer or note editor. */
  activeStoryKey() {
    if (!this.active) return;
    let context = this.headerContext;
    return context ? headerFooterStoryKey(this.host.model(), context.kind, context.slot, this.shownSection) : this.activeNote && `${this.activeNote.kind}:${this.activeNote.id}`;
  }
  /**
   * Find's way into a story on the continuous surface: shows the header or footer's section (or
   * the note), opens its editor when editing is allowed and selects `from`..`to` in it.
   */
  showStory(story, from, to, canvas, paper) {
    let view = this.host.view();
    if (!view) return;
    this.closeActive?.();
    let target;
    story.kind === "header" || story.kind === "footer" ? ((this.shownSection !== story.sectionIndex || !this.headerEl) && selectSectionStart(view, this.host.model(), story.sectionIndex), this.render(canvas, paper), target = (story.kind === "header" ? this.headerEl : this.footerEl)?.querySelector(`[data-slot="${story.slot}"]`)) : (story.kind === "footnote" || story.kind === "endnote") && (target = [
      ...this.notesEl?.querySelectorAll(
        `li[data-docx-note-kind="${story.kind}"]`
      ) ?? []
    ].find((item) => item.dataset.docxNoteId === story.id)), target?.scrollIntoView?.({ block: "center" }), target?.dispatchEvent(new MouseEvent("dblclick", { bubbles: true }));
    let active2 = this.active;
    if (!active2) return;
    let size = active2.state.doc.content.size, selection = TextSelection.create(
      active2.state.doc,
      Math.min(from, size),
      Math.min(to, size)
    );
    active2.dispatch(active2.state.tr.setSelection(selection).scrollIntoView());
  }
};

// src/docx/view-modes.ts
var loadView = {
  web: () => import('./view-web-XB34YB2R.js'),
  read: () => import('./view-read-Z7QX5NEU.js'),
  outline: () => import('./view-outline-2HRQFFV4.js'),
  focus: () => import('./view-focus-GQA4MSYY.js')
}, ViewModes = class {
  constructor(host) {
    this.host = host;
  }
  host;
  mode = "draft";
  presentation;
  focus;
  pending = "draft";
  sequence = 0;
  readFrom = "draft";
  outlineFrom = "draft";
  scroll = /* @__PURE__ */ new Map();
  get active() {
    return this.focus ? "focus" : this.mode;
  }
  select(mode) {
    this.request(mode, false);
  }
  request(mode, restoring) {
    if (mode === this.pending) return;
    this.pending = mode;
    let sequence = ++this.sequence;
    if (mode === this.mode || mode === "draft" || mode === "print") {
      this.apply(mode, void 0, restoring);
      return;
    }
    loadView[mode]().then((module) => {
      sequence !== this.sequence || !this.host.element.isConnected || this.apply(mode, module.mountView, restoring);
    }).catch((error) => {
      sequence === this.sequence && (this.pending = this.active, this.syncControls(), this.host.reportError(error));
    });
  }
  escape() {
    if (this.presentation?.escape?.()) return true;
    if (this.active === "focus") this.select(this.mode);
    else if (this.mode === "read") this.request(this.readFrom, true);
    else return false;
    return true;
  }
  run(action) {
    this.mode === "outline" && (action.key === "close" ? this.request(this.outlineFrom, true) : this.presentation?.run?.(action));
  }
  sync() {
    let view = this.host.view();
    this.presentation?.sync?.(view), this.focus?.sync?.(view);
  }
  disconnect() {
    ++this.sequence, this.pending = this.active, (this.focus || this.mode === "read" || this.mode === "outline") && (this.pending = "draft", this.apply("draft"));
  }
  apply(mode, mount, restoring = false) {
    let { host } = this, paper = host.paper(), canvas = paper?.parentElement, frame = canvas?.closest(".dve-frame");
    if (!paper || !canvas || !frame) {
      this.pending = this.active;
      return;
    }
    let focusOwned = this.ownsFocus(), toolbar = host.toolbar(), previous = this.mode, focusWasActive = !!this.focus, scrollBefore = { top: canvas.scrollTop, left: canvas.scrollLeft };
    if (this.focus?.dispose(), this.focus = void 0, frame.removeAttribute("data-focus-view"), mode === "focus" && mount)
      frame.setAttribute("data-focus-view", ""), this.focus = mount({
        ...host,
        frame,
        canvas,
        paper,
        toolbar,
        leave: () => this.select(this.mode)
      });
    else if (mode !== "focus" && mode !== previous) {
      host.beforeViewChange?.(), this.scroll.set(previous, scrollBefore), this.presentation?.dispose(), this.presentation = void 0, restoring || (mode === "read" && previous !== "read" && (this.readFrom = previous), mode === "outline" && previous !== "outline" && (this.outlineFrom = previous)), this.mode = mode, canvas.dataset.documentView = mode, canvas.toggleAttribute("data-print-view", mode === "print"), host.printEditing?.(mode === "print");
      let printLayout = host.printLayout();
      printLayout?.setActive(mode === "print"), paper.hidden = false, this.presentation = mount?.({
        ...host,
        frame,
        canvas,
        paper,
        toolbar,
        leave: () => this.escape()
      }), host.configureRibbon?.(), host.refreshEditable?.(), mode === "print" && printLayout && printLayout.relayoutNow(host.model());
    }
    if (this.syncControls(), host.refreshControls(), host.element.isConnected && focusOwned) {
      let view = host.view();
      this.mode === "read" || !view?.editable ? canvas.focus({ preventScroll: true }) : focusView(view);
    }
    let scroll = mode === "focus" || focusWasActive ? scrollBefore : this.scroll.get(this.mode);
    scroll && this.mode !== "read" && (canvas.scrollTop = scroll.top, canvas.scrollLeft = scroll.left);
  }
  /** Whether the keyboard focus is in the editor (its shadow tree included). */
  ownsFocus() {
    let { element } = this.host, active2 = element.getRootNode().activeElement;
    return !!(active2 && (active2 === element || element.contains(active2)));
  }
  syncControls() {
    let toolbar = this.host.toolbar(), select = toolbar && findLocalizedControl(toolbar, "Layout view");
    select && (select.value = this.active, syncSelectTitles(select.parentElement ?? toolbar)), this.host.statusBar()?.setViewMode(this.active);
  }
};
var ALIGNMENTS = ["top", "center", "both", "bottom"];
function pageSetupChange(model, index, section3, key3, value) {
  switch (key3) {
    case "margin":
      return setMargins(model, index, value);
    case "size":
      return setPageSize(model, index, value);
    case "orientation":
      return setOrientation(model, index, value === "landscape" ? "landscape" : "portrait");
    case "columns":
      return value === "left" || value === "right" ? withSection(model, index, (part) => ({
        ...part,
        columns: unequalColumnPreset(part, value, model.gutterAtTop)
      })) : setColumns(model, index, Math.max(1, Number(value) || 1));
    case "numberFormat":
      return setPageNumbering(model, index, {
        format: ST_NumberFormat.find((item) => item === value) ?? "decimal"
      });
    case "numberStart":
      return setPageNumbering(model, index, { restart: value === "restart" });
    case "verticalAlign":
      return setVerticalAlign(model, index, ALIGNMENTS.find((item) => item === value) ?? "top");
    case "lineNumbers":
      return setLineNumbering(
        model,
        index,
        value === "continuous" || value === "newPage" || value === "newSection" ? value : "none"
      );
    case "titlePage":
      return setTitlePage(model, index, !section3.titlePage);
  }
}

// src/docx/auto-fit.ts
function autoFitZoom(availableWidth, pageWidth) {
  if (!(!(availableWidth > 0) || !(pageWidth > 0)))
    return availableWidth >= pageWidth ? 100 : Math.max(25, Math.floor(availableWidth / pageWidth * 100));
}
function pinchZoom(startPercent, scale, min, max) {
  return scale > 0 ? Math.min(max, Math.max(min, Math.round(startPercent * scale))) : startPercent;
}

// src/docx/status-bar.ts
var ZOOM_MIN = 25, ZOOM_MAX = 200, LAYOUT_ICONS = {
  draft: "M4 5h12 M4 8h12 M4 11h9 M4 14h10",
  read: "M10 6C8 4 5 4 2 5v10c3-1 6-1 8 1 2-2 5-2 8-1V5c-3-1-6-1-8 1z M10 6v10",
  outline: "M3 5h2 M7 5h10 M5 9h2 M9 9h8 M5 13h2 M9 13h8",
  focus: "M3 8V3h5 M12 3h5v5 M17 12v5h-5 M8 17H3v-5",
  web: "M3 5h14v10H3z M3 8h14",
  print: "M5 3h10v14H5z M8 7h4 M8 10h4"
};
function createStatusBar(handlers) {
  defineStatusBar(), defineZoomSlider();
  for (let [name, d] of Object.entries(LAYOUT_ICONS)) registerIcon(`word-view-${name}`, d);
  let element = document.createElement("office-ui-status-bar");
  element.className = "dve-status";
  let slider = document.createElement("office-ui-zoom-slider");
  slider.slot = "end", slider.setAttribute("min", String(ZOOM_MIN)), slider.setAttribute("max", String(ZOOM_MAX)), slider.className = "dve-zoom", element.append(slider);
  let model = {
    page: "",
    words: "",
    language: "",
    notes: 0,
    notesAvailable: true,
    mode: "draft",
    zoom: 100
  }, layout = statusLayout(0), locale = () => normalizeEditorLocale(element.dataset.editorLocale), render = () => {
    let t = locale(), noteKey = model.notes === 1 ? "status.note" : "status.notes", view = ([mode, key3]) => ({
      id: mode,
      icon: `word-view-${mode}`,
      label: translate(t, key3),
      pressed: model.mode === mode
    });
    element.state = {
      items: [
        {
          id: "page",
          text: layout.compactPage ? compactPageText(model.page) : model.page,
          title: layout.compactPage ? `${model.page}. ${translate(t, "nav.approximate")}` : translate(t, "nav.approximate"),
          live: true
        },
        ...layout.words && model.words ? [{ id: "words", text: model.words, title: translate(t, "Word count"), action: true }] : [],
        ...model.language && layout.language ? [{ id: "language", text: model.language, narrowHide: true }] : []
      ],
      toggles: [
        {
          id: "notes",
          icon: "warning",
          label: translate(t, noteKey).replace("{count}", String(model.notes)),
          text: translate(t, noteKey).replace("{count}", String(model.notes)),
          hidden: model.notes === 0 || !model.notesAvailable
        }
      ],
      views: layout.views ? DOCUMENT_VIEWS.map(view) : false
    }, slider.setAttribute("out-label", translate(t, "Zoom out")), slider.setAttribute("in-label", translate(t, "Zoom in")), slider.setAttribute("slider-label", translate(t, "Zoom level")), slider.value = model.zoom;
  };
  return element.addEventListener("office-status-activate", (event) => {
    let { id } = event.detail;
    if (id === "notes") handlers.showCompatibilityNotes();
    else if (id === "words") {
      let button2 = element.shadowRoot?.querySelector(
        'button[data-item="words"]'
      );
      button2 && handlers.showWordCount(button2);
    } else isDocumentView(id) && handlers.setViewMode(id);
  }), slider.addEventListener("input", () => handlers.setZoom(slider.value)), render(), watchStatusWidth(element, (width) => {
    layout = statusLayout(width), render();
  }), {
    element,
    setPageAndWords(pageText, wordText) {
      model.page = pageText, model.words = wordText, render();
    },
    setLanguage(value) {
      model.language = value, render();
    },
    setNoteCount(count) {
      model.notes = count, render();
    },
    setNotesAvailable(available) {
      model.notesAvailable !== available && (model.notesAvailable = available, render());
    },
    setViewMode(mode) {
      model.mode = mode, render();
    },
    setZoom(value) {
      model.zoom = value, render();
    },
    relocalize: render
  };
}
var PageController = class {
  constructor(host) {
    this.host = host;
    this.views = new ViewModes(host);
  }
  host;
  zoom = 1;
  views;
  get viewMode() {
    return this.views.mode;
  }
  /** True once the user picked a zoom; the automatic fit to a narrow viewport then stays out. */
  userZoomed = false;
  observed;
  /** What the lazily loaded header and footer designs build on (so they share these modules). */
  tools = {
    enableSlot,
    newHeaderFooterId,
    nextPartName,
    withSlot,
    sectionsOf,
    currentSectionIndex
  };
  /** Page setup applies to the section holding the selection, as in Word, and is undoable. */
  changePageSetup(key3, value) {
    let view = this.host.view();
    if (!view?.editable || !this.host.canEditOutsideBody()) return;
    let model = this.host.model(), index = currentSectionIndex(view, model), section3 = sectionsOf(model)[index];
    if (!section3) return;
    let next = pageSetupChange(model, index, section3, key3, value);
    this.dispatchSections(next);
  }
  /** Shows the selection's section settings in the Layout tab. */
  syncControls() {
    let view = this.host.view(), toolbar = this.host.toolbar();
    if (!view || !toolbar) return;
    let model = this.host.model(), section3 = sectionsOf(model)[currentSectionIndex(view, model)];
    if (!section3) return;
    let setSelect = (label, value) => {
      let select = findLocalizedControl(toolbar, label);
      select && (select.value = value);
    };
    setSelect("Orientation", section3.orientation), setSelect("Hyphenation", model.autoHyphenation ? "auto" : "none"), setSelect("Page size", pageSizeOf(section3) ?? ""), setSelect("Vertical alignment", section3.verticalAlign ?? "top");
    for (let button2 of toolbar.querySelectorAll(
      '[data-localearialabel="Different odd and even pages"]'
    ))
      button2.setAttribute("aria-pressed", String(!!model.evenAndOddHeaders));
    setSelect("Columns", columnPreset(section3.columns)), setSelect(
      "Line numbers",
      section3.lineNumberSettings ? section3.lineNumberSettings.restart : "none"
    ), setSelect("Page number format", section3.pageNumbering?.format ?? "decimal"), setSelect(
      "Page numbering",
      section3.pageNumbering?.start !== void 0 ? "restart" : "continue"
    );
    for (let button2 of toolbar.querySelectorAll('[data-localearialabel="Different first page"]'))
      button2.setAttribute("aria-pressed", String(!!section3.titlePage));
  }
  /** The section holding the selection, for the Page Setup dialog. */
  currentSection() {
    let view = this.host.view(), model = this.host.model();
    return view ? sectionsOf(model)[currentSectionIndex(view, model)] : void 0;
  }
  /** Applies the Page Setup dialog to the current section as one undoable step. */
  applyPageSetupValues(values) {
    let view = this.host.view();
    if (!view?.editable || !this.host.canEditOutsideBody()) return;
    let model = this.host.model();
    this.dispatchSections(applyPageSetup(model, currentSectionIndex(view, model), values));
  }
  /** Layout > More Columns, recorded as one undoable section edit. */
  applyColumns(columns, footnoteColumns) {
    let view = this.host.view();
    if (!view?.editable || !this.host.canEditOutsideBody()) return;
    let model = this.host.model();
    this.dispatchSections(
      withSection(model, currentSectionIndex(view, model), (section3) => ({
        ...section3,
        columns,
        ...footnoteColumns === void 0 ? {} : { footnoteColumns }
      }))
    );
  }
  /** Layout > Line Numbers options, recorded as one undoable section edit. */
  applyLineNumberSettings(settings) {
    let view = this.host.view();
    if (!view?.editable || !this.host.canEditOutsideBody()) return;
    let model = this.host.model();
    this.dispatchSections(
      withSection(model, currentSectionIndex(view, model), (section3) => {
        let { lineNumbering: _on, lineNumberSettings: _settings, ...rest } = section3;
        return settings ? { ...rest, lineNumbering: true, lineNumberSettings: settings } : rest;
      })
    );
  }
  /** Design > Watermark: a text or picture watermark in every header (or none), one undoable step. */
  applyWatermark(spec) {
    this.changeHeaderFooter((model) => withWatermark(model, spec, newHeaderFooterId));
  }
  /** The document's current watermark, for the Watermark dialog. */
  currentWatermark() {
    return currentWatermark(this.host.model());
  }
  /** Layout > Page Borders, recorded as one undoable section edit. */
  applyPageBorders(borders) {
    let view = this.host.view();
    if (!view?.editable || !this.host.canEditOutsideBody()) return;
    let model = this.host.model();
    this.dispatchSections(
      withSection(model, currentSectionIndex(view, model), (section3) => {
        let { pageBorders: _previous, ...rest } = section3;
        return borders ? { ...rest, pageBorders: borders } : rest;
      })
    );
  }
  /** Insert > Page Number: a PAGE field in the header or footer, creating the part when needed. */
  insertPageNumber(position, align, style, slot2 = "default") {
    return this.changeHeaderFooter(
      (model) => withPageNumber(
        model,
        position,
        align,
        newHeaderFooterId,
        this.host.view() ? currentSectionIndex(this.host.view(), model) : 0,
        style,
        slot2
      )
    );
  }
  /** Insert > Header / Footer: an empty part when the document has none. */
  insertHeaderFooter(kind, slot2 = "default") {
    return this.changeHeaderFooter(
      (model) => withBlankHeaderFooter(
        model,
        kind === "header" ? "headers" : "footers",
        newHeaderFooterId,
        this.host.view() ? currentSectionIndex(this.host.view(), model) : 0,
        slot2
      )
    );
  }
  /** Applies a change to the headers and footers of the model; false when it cannot be made. */
  changeHeaderFooter(change) {
    let view = this.host.view();
    if (!view?.editable || !this.host.canEditOutsideBody()) return false;
    let next = change(this.host.model());
    return next === this.host.model() || sectionPartsJson(next.sections) === view.state.doc.attrs.sectionParts && sectionLayoutJson(next.sections ?? []) === view.state.doc.attrs.sections && !!next.evenAndOddHeaders === view.state.doc.attrs.evenAndOddHeaders || this.dispatchSections(next), true;
  }
  /**
   * Design > Page Color (document-wide, undoable): hex with or without `#`, or `none` to clear. A
   * Theme Colors pick keeps its reference (`w:background/@w:themeColor`), so the page colour
   * follows a later theme change.
   */
  setPageColor(value, theme) {
    let view = this.host.view();
    if (!view?.editable || !this.host.canEditOutsideBody()) return;
    let hex = value.replace(/^#/, "").toUpperCase(), color = /^[0-9A-F]{6}$/.test(hex) ? hex : null;
    view.dispatch(
      view.state.tr.setDocAttribute("pageColor", color).setDocAttribute("pageColorTheme", color && theme ? theme : null)
    );
  }
  /** Layout > Hyphenation: `auto` sets `w:autoHyphenation`, `none` clears it (document-wide, undoable). */
  setHyphenation(value) {
    let view = this.host.view();
    !view?.editable || !this.host.canEditOutsideBody() || view.dispatch(view.state.tr.setDocAttribute("autoHyphenation", value === "auto"));
  }
  /** Header & Footer > Different Odd & Even Pages (document-wide, undoable). */
  toggleEvenOddHeaders() {
    let view = this.host.view();
    !view?.editable || !this.host.canEditOutsideBody() || view.dispatch(
      view.state.tr.setDocAttribute("evenAndOddHeaders", !view.state.doc.attrs.evenAndOddHeaders)
    );
  }
  insertSectionBreak(kind) {
    let view = this.host.view();
    if (!(!view?.editable || !this.host.canEditOutsideBody()))
      try {
        this.dispatchSections(insertSectionBreak(view, this.host.model(), kind));
      } catch (cause) {
        this.host.reportError(cause);
      }
  }
  /** Records page geometry and section layout on the editor document as one undoable step. */
  dispatchSections(next, undoable = true) {
    let view = this.host.view();
    if (!view) return;
    let { page } = next;
    view.dispatch(
      closeHistory(view.state.tr).setMeta("addToHistory", undoable).setDocAttribute("pageWidth", page.width).setDocAttribute("pageHeight", page.height).setDocAttribute("marginTop", page.marginTop).setDocAttribute("marginRight", page.marginRight).setDocAttribute("marginBottom", page.marginBottom).setDocAttribute("marginLeft", page.marginLeft).setDocAttribute("sections", next.sections ? sectionLayoutJson(next.sections) : null).setDocAttribute("sectionParts", sectionPartsJson(next.sections)).setDocAttribute("evenAndOddHeaders", !!next.evenAndOddHeaders)
    );
  }
  /** Page size and margins from the model; one multi-column section also shows its columns. */
  refreshPageStyles() {
    let paper = this.host.paper();
    if (!paper) return;
    let model = this.host.model();
    this.observeViewport(paper.parentElement), applyPageStyles(paper, model, this.zoom);
    let sections = model.sections ?? [], columns = sections.length === 1 ? sections[0]?.columns : void 0, multiple = columns && columns.count > 1;
    paper.style.columnCount = multiple && columns.equalWidth ? String(columns.count) : "", paper.style.columnGap = multiple ? `${(columns.spacingTwips ?? 720) / 15 * this.zoom}px` : "", paper.style.columnRule = multiple && columns.separator ? "1px solid currentColor" : "";
  }
  /** Zoom to 100%, the page width or a whole page, from the section holding the selection. */
  zoomTo(mode) {
    mode === "pages" && this.viewMode !== "print" && this.setViewMode("print");
    let percent2 = this.measureFit(mode);
    this.setZoom(percent2 ?? 100, percent2 !== void 0 && mode === "pages");
  }
  /** Fit the current section in the available viewport, without changing the document view. */
  measureFit(mode) {
    let canvas = this.host.paper()?.parentElement, section3 = this.currentSection();
    if (!canvas || !section3) return;
    let style = getComputedStyle(canvas), pad = (a, b) => (parseFloat(a) || 0) + (parseFloat(b) || 0);
    return fitZoomPercent(
      mode,
      {
        width: canvas.clientWidth - pad(style.paddingLeft, style.paddingRight),
        height: canvas.clientHeight - pad(style.paddingTop, style.paddingBottom)
      },
      { width: section3.pageWidthTwips / 15, height: section3.pageHeightTwips / 15 }
    );
  }
  /** A zoom the user chose (slider, ribbon, dialog, pinch); it ends the automatic fit. */
  setZoom(percent2, sideBySide = false) {
    this.userZoomed = true, this.applyZoom(percent2, sideBySide);
  }
  /**
   * Fits the page to the canvas width while the user has not chosen a zoom, so a phone or a narrow
   * window shows the whole page width (as Word for the web and mobile do) and the zoom returns to
   * 100% when the window grows. Runs on resize and orientation change.
   */
  autoFit() {
    if (this.userZoomed || this.viewMode === "web" || this.viewMode === "read") return;
    let canvas = this.host.paper()?.parentElement;
    if (!canvas || canvas.hasAttribute("data-multipage")) return;
    let style = getComputedStyle(canvas), available = canvas.clientWidth - (parseFloat(style.paddingLeft) || 0) - (parseFloat(style.paddingRight) || 0), percent2 = autoFitZoom(available, this.host.model().page.width);
    percent2 !== void 0 && Math.round(this.zoom * 100) !== percent2 && this.applyZoom(percent2);
  }
  observeViewport(canvas) {
    if (!canvas || this.observed === canvas || (this.observed = canvas, this.watchPinch(canvas), typeof ResizeObserver > "u")) return;
    let width = canvas.clientWidth;
    new ResizeObserver(() => {
      canvas.clientWidth !== width && (width = canvas.clientWidth, this.autoFit());
    }).observe(canvas), queueMicrotask(() => this.autoFit());
  }
  /** Two-finger pinch over the canvas zooms the page; one finger keeps scrolling. */
  watchPinch(canvas) {
    let start2, distance = (e) => {
      let [a, b] = [e.touches[0], e.touches[1]];
      return a && b ? Math.hypot(a.clientX - b.clientX, a.clientY - b.clientY) : 0;
    };
    canvas.addEventListener(
      "touchstart",
      (e) => {
        start2 = e.touches.length === 2 ? { distance: distance(e), percent: Math.round(this.zoom * 100) } : void 0;
      },
      { passive: true }
    ), canvas.addEventListener(
      "touchmove",
      (e) => {
        !start2 || e.touches.length !== 2 || start2.distance <= 0 || (e.cancelable && e.preventDefault(), this.setZoom(pinchZoom(start2.percent, distance(e) / start2.distance, ZOOM_MIN, ZOOM_MAX)));
      },
      { passive: false }
    ), canvas.addEventListener("touchend", () => start2 = void 0, { passive: true });
  }
  /** `sideBySide` lays Print Layout's pages out two across (View > Multiple Pages). */
  applyZoom(percent2, sideBySide = false) {
    let before = Math.round(this.zoom * 100);
    this.zoom = percent2 / 100, this.host.paper()?.parentElement?.toggleAttribute("data-multipage", sideBySide), this.refreshPageStyles();
    let toolbar = this.host.toolbar(), select = toolbar && findLocalizedControl(toolbar, "Zoom");
    select && [...select.options].some((option) => option.value === String(percent2)) && (select.value = String(percent2)), this.host.statusBar()?.setZoom(percent2), Math.round(percent2) !== before && emit(this.host.element, "zoom-change", Math.round(percent2));
  }
  setViewMode(mode) {
    this.views.select(mode);
  }
  /** Re-lays out Print Layout after a model change (coalesced unless `immediate`, for a swapped document). */
  relayout(immediate = false) {
    if (this.viewMode !== "print") return;
    let printLayout = this.host.printLayout();
    immediate ? printLayout?.relayoutNow(this.host.model()) : printLayout?.scheduleRelayout(this.host.model());
  }
  print() {
    this.host.printLayout()?.print(this.host.model(), (message) => emit(this.host.element, "document-warning", message));
  }
};
var HANDLES = [
  ["l", "t"],
  ["t"],
  ["r", "t"],
  ["r"],
  ["r", "b"],
  ["b"],
  ["l", "b"],
  ["l"]
], KEY = { l: "cropLeft", t: "cropTop", r: "cropRight", b: "cropBottom" }, MIN_PX = 8;
function dragCrop(crop, sides, dx, dy, whole) {
  let fx = dx / Math.max(1, whole.widthPx), fy = dy / Math.max(1, whole.heightPx), next = { ...crop };
  sides.length || (next.cropLeft -= fx, next.cropRight += fx, next.cropTop -= fy, next.cropBottom += fy), sides.includes("l") && (next.cropLeft += fx), sides.includes("r") && (next.cropRight -= fx), sides.includes("t") && (next.cropTop += fy), sides.includes("b") && (next.cropBottom -= fy);
  let spanX = (1 - next.cropLeft - next.cropRight) * whole.widthPx, spanY = (1 - next.cropTop - next.cropBottom) * whole.heightPx;
  return isValidPictureCrop(next) && spanX >= MIN_PX && spanY >= MIN_PX ? next : crop;
}
function sourceOf(frame) {
  let img = frame.querySelector("img");
  if (img?.src) return img.src;
  let image = frame.querySelector("image");
  return image?.getAttribute("href") ?? image?.getAttribute("xlink:href") ?? void 0;
}
var active;
function isCropping(pos) {
  return !!(active && (pos === void 0 || active.pos === pos));
}
function endCropMode() {
  active?.end(true);
}
function startCropMode(view, pos) {
  endCropMode();
  let node = view.state.doc.nodeAt(pos), frame = view.nodeDOM(pos);
  if (!isPictureNode(node) || node.attrs.vmlFloat && !node.attrs.vmlPicture || !(frame instanceof HTMLElement) || frame.closest("[data-print-view]")) return false;
  let picture = pictureOf(node), start2 = pictureCropOf(picture), whole = uncroppedPictureSize(picture), crop = start2, doc = frame.ownerDocument, overlay = doc.createElement("div");
  overlay.className = "dve-crop-overlay", overlay.setAttribute("aria-hidden", "true");
  let ghost = doc.createElement("div");
  ghost.className = "dve-crop-ghost";
  let cropWindow = doc.createElement("div");
  cropWindow.className = "dve-crop-window";
  let shown = doc.createElement("div");
  shown.className = "dve-crop-shown", cropWindow.append(shown);
  let src = sourceOf(frame);
  for (let layer of [ghost, shown])
    src && (layer.style.backgroundImage = `url("${src.replace(/"/g, "%22")}")`);
  overlay.append(ghost, cropWindow);
  let handles = HANDLES.map((sides) => {
    let handle = doc.createElement("span");
    return handle.className = `dve-crop-handle dve-crop-${sides.join("")}`, handle.dataset.sides = sides.join(""), overlay.append(handle), handle;
  }), root = frame.getRootNode();
  (root instanceof ShadowRoot ? root : doc.body).append(overlay);
  let zoomOf = () => frame.getBoundingClientRect().width / Math.max(1, frame.offsetWidth) || 1, layout = () => {
    let box = frame.getBoundingClientRect(), zoom = zoomOf(), originX = box.left - start2.cropLeft * whole.widthPx * zoom, originY = box.top - start2.cropTop * whole.heightPx * zoom, left = originX + crop.cropLeft * whole.widthPx * zoom, top = originY + crop.cropTop * whole.heightPx * zoom;
    Object.assign(overlay.style, {
      left: `${left}px`,
      top: `${top}px`,
      width: `${(1 - crop.cropLeft - crop.cropRight) * whole.widthPx * zoom}px`,
      height: `${(1 - crop.cropTop - crop.cropBottom) * whole.heightPx * zoom}px`
    });
    for (let layer of [ghost, shown])
      Object.assign(layer.style, {
        left: `${originX - left}px`,
        top: `${originY - top}px`,
        width: `${whole.widthPx * zoom}px`,
        height: `${whole.heightPx * zoom}px`
      });
  };
  layout();
  let drag = (sides) => (event) => {
    if (event.button !== 0) return;
    event.preventDefault(), event.stopPropagation();
    let zoom = zoomOf(), from = crop, x = event.clientX, y = event.clientY, move = (moveEvent) => {
      crop = dragCrop(
        from,
        sides,
        (moveEvent.clientX - x) / zoom,
        (moveEvent.clientY - y) / zoom,
        whole
      ), layout();
    }, up = () => {
      doc.removeEventListener("pointermove", move), doc.removeEventListener("pointerup", up);
    };
    doc.addEventListener("pointermove", move), doc.addEventListener("pointerup", up);
  };
  for (let handle of handles)
    handle.addEventListener("pointerdown", drag(handle.dataset.sides.split("")));
  overlay.addEventListener("pointerdown", (event) => {
    let handle = event.composedPath()[0];
    handle instanceof Element && handle.classList.contains("dve-crop-handle") || drag([])(event);
  });
  let outside = (event) => {
    let path = event.composedPath(), command = path.some(
      (target) => target instanceof HTMLElement && target.dataset.pictureCrop !== void 0
    );
    !path.includes(overlay) && !command && end3(true);
  }, keys = (event) => {
    event.key !== "Enter" && event.key !== "Escape" || (event.preventDefault(), event.stopPropagation(), end3(true));
  }, end3 = (apply) => {
    if (active?.end !== end3) return;
    active = void 0, overlay.remove(), doc.removeEventListener("pointerdown", outside, true), doc.removeEventListener("keydown", keys, true), doc.defaultView?.removeEventListener("scroll", layout, true), doc.defaultView?.removeEventListener("resize", layout);
    let changed = Object.values(KEY).some(
      (key3) => Math.abs(crop[key3] - start2[key3]) > 1e-6
    );
    apply && changed && view.state.doc.nodeAt(pos) === node && setPictureCropAt(view, pos, crop), view.isDestroyed || focusView(view);
  };
  return doc.addEventListener("pointerdown", outside, true), doc.addEventListener("keydown", keys, true), doc.defaultView?.addEventListener("scroll", layout, true), doc.defaultView?.addEventListener("resize", layout), active = { pos, end: end3 }, true;
}
function thumbnail(preset) {
  let svg = shapeSvg(newShape(preset), 22, 22);
  if (!svg) return;
  let parsed = new DOMParser().parseFromString(svg, "image/svg+xml").documentElement;
  return parsed.localName === "svg" ? document.importNode(parsed, true) : void 0;
}
function openShapePicker(anchor, onPick, onClose) {
  let locale = localeOf(anchor), say = (text) => translate(locale, text), pop = document.createElement("div");
  pop.className = "ribbon-popover shape-picker", pop.setAttribute("role", "dialog"), pop.setAttribute("aria-label", say("Shapes"));
  let cells = [];
  for (let group of SHAPE_PALETTE) {
    let section3 = document.createElement("section"), heading2 = document.createElement("h4");
    heading2.textContent = say(group.name);
    let grid = document.createElement("div");
    grid.className = "shape-picker-grid";
    for (let item of group.shapes) {
      let cell = document.createElement("button");
      cell.type = "button", cell.dataset.preset = item.preset, cell.title = say(item.name), cell.setAttribute("aria-label", say(item.name));
      let picture = thumbnail(item.preset);
      picture && cell.append(picture), cell.addEventListener("mousedown", (event) => event.preventDefault()), cell.addEventListener("click", () => {
        onPick(item.preset), onClose();
      }), cell.addEventListener("keydown", (event) => {
        let at = cells.indexOf(cell), step = { ArrowRight: 1, ArrowLeft: -1, ArrowDown: 8, ArrowUp: -8 }[event.key];
        step !== void 0 && (event.preventDefault(), cells[Math.min(cells.length - 1, Math.max(0, at + step))]?.focus());
      }), cells.push(cell), grid.append(cell);
    }
    section3.append(heading2, grid), pop.append(section3);
  }
  mountPopover(anchor, pop, anchor) && cells[0]?.focus({ preventScroll: true });
}
var linkRangeAt = (view, pos) => wordLinkRangeAt(view.state, pos), fieldLinkAtSelection = (view) => linkRangeAt(view, view.state.selection.from) ? void 0 : fieldLinkAt(view.state.doc, view.state.selection.from);
function linkAtSelection(view) {
  let range = linkRangeAt(view, view.state.selection.from), { href, anchor, tooltip } = range?.mark.attrs ?? fieldLinkAtSelection(view)?.link ?? {};
  if (!(!href && !anchor))
    return {
      ...href ? { href } : {},
      ...anchor ? { anchor } : {},
      ...tooltip ? { tooltip } : {}
    };
}
function applyLink(view, target, displayText) {
  let field2 = view.editable && view.state.selection.empty ? fieldLinkAtSelection(view) : void 0;
  if (field2 && /^\s*HYPERLINK\b/i.test(field2.field.instr) && (target.href || target.anchor)) {
    if (target.href && !isNavigableHref(target.href))
      throw new Error("Links must start with http://, https://, mailto:, tel: or ftp://.");
    let tr = view.state.tr;
    return setFieldInstruction(tr, field2.field, hyperlinkInstruction(target)) ? (view.dispatch(tr.scrollIntoView()), true) : false;
  }
  return applyWordLink(target, displayText)(view.state, view.dispatch, view);
}
function removeLink(view) {
  let field2 = view.editable && view.state.selection.empty ? fieldLinkAtSelection(view) : void 0;
  if (field2) {
    let tr = view.state.tr;
    return unlinkFields(tr, [field2.field]) ? (view.dispatch(tr.scrollIntoView()), true) : false;
  }
  return removeWordLink(view.state, view.dispatch, view);
}
function goToBookmark(view, name) {
  let range = bookmarkRanges(view.state.doc).find((item) => item.name === name);
  if (!range) return false;
  let dom = view.nodeDOM(view.state.doc.resolve(range.from).before());
  return dom instanceof HTMLElement && dom.scrollIntoView({ block: "center" }), true;
}
function bookmarkNames(view) {
  return bookmarkRanges(view.state.doc).map((range) => range.name).filter((name) => !name.startsWith("_"));
}
function followLinkAt(view, pos) {
  let range = linkRangeAt(view, pos), { href, anchor } = range?.mark.attrs ?? fieldLinkAt(view.state.doc, pos)?.link ?? {};
  return isNavigableHref(href) ? (window.open(href, "_blank", "noopener,noreferrer"), true) : anchor ? goToBookmark(view, String(anchor)) : false;
}

// src/docx/link-dialog.ts
function field(label, control) {
  let wrapper = document.createElement("label"), text = document.createElement("span");
  return text.textContent = label, control.setAttribute("aria-label", label), wrapper.append(text, control), wrapper;
}
function button(label, primary2 = false) {
  let element = document.createElement("button");
  return element.type = "button", element.textContent = label, primary2 && (element.className = "dve-dialog-primary"), element;
}
function createLinkDialog(options) {
  let element = createDialogShell("Insert link", "dve-link-dialog"), display = document.createElement("input");
  display.type = "text";
  let address = document.createElement("input");
  address.type = "url", address.placeholder = "https://";
  let place3 = document.createElement("select"), tooltip = document.createElement("input");
  tooltip.type = "text";
  let displayField = field("Text to display", display), remove = button("Remove link"), cancel = button("Cancel"), confirm = button("Insert", true), actions = dialogActions(remove, cancel, confirm);
  element.append(
    displayField,
    field("Address", address),
    field("Place in this document", place3),
    field("ScreenTip", tooltip),
    actions
  );
  let close2 = () => {
    setDialogOpen(element, false), focusView(options.getView());
  }, submit = () => {
    let view = options.getView();
    if (!view) return;
    let href = address.value.trim(), anchor = place3.value, tip = tooltip.value.trim();
    try {
      !href && !anchor ? removeLink(view) : applyLink(
        view,
        { ...href ? { href } : { anchor }, ...tip && { tooltip: tip } },
        display.value.trim() || void 0
      ), close2();
    } catch (cause) {
      options.onError(cause instanceof Error ? cause : new Error(String(cause)));
    }
  };
  return address.addEventListener("input", () => {
    address.value && (place3.value = "");
  }), place3.addEventListener("change", () => {
    place3.value && (address.value = "");
  }), remove.addEventListener("click", () => {
    let view = options.getView();
    view && removeLink(view), close2();
  }), cancel.addEventListener("click", close2), confirm.addEventListener("click", submit), onDialogDismiss(element, close2), element.addEventListener("keydown", (event) => {
    event.key === "Enter" && event.target instanceof HTMLInputElement && (event.preventDefault(), submit());
  }), {
    element,
    open() {
      let view = options.getView();
      if (!view) return;
      let existing = linkAtSelection(view), { from, to, empty } = view.state.selection;
      display.value = empty ? "" : view.state.doc.textBetween(from, to, " "), displayField.hidden = !empty || !!existing, address.value = existing?.href ?? "", tooltip.value = existing?.tooltip ?? "", place3.replaceChildren(
        new Option("\u2014", ""),
        ...bookmarkNames(view).map((name) => new Option(name, name))
      ), place3.value = existing?.anchor ?? "", remove.hidden = !existing, setDialogOpen(element, true), (existing?.anchor ? place3 : address).focus();
    },
    close: close2,
    setLocale(locale) {
      localizeDialog(element, locale);
    },
    get isOpen() {
      return isDialogOpen(element);
    }
  };
}
var CROP_SIDES = [
  ["cropLeft", "Left"],
  ["cropRight", "Right"],
  ["cropTop", "Top"],
  ["cropBottom", "Bottom"]
], CROP_ERROR = "The crop must leave part of the picture showing.", percent = (fraction) => String(+(fraction * 100).toFixed(2));
function createPictureDialog(getView) {
  let element = createDialogShell("Format picture", "dve-picture-dialog"), alt = document.createElement("textarea");
  alt.rows = 3;
  let width = numberInput(16, 2e4, 1), height = numberInput(16, 2e4, 1), lock = document.createElement("input");
  lock.type = "checkbox", lock.checked = true;
  let lockLabel = document.createElement("label");
  lockLabel.className = "dve-dialog-check";
  let lockText = document.createElement("span");
  lockText.textContent = "Lock aspect ratio", lockLabel.append(lock, lockText);
  let sizes = document.createElement("div");
  sizes.className = "dve-dialog-row", sizes.append(labelled("Width", width), labelled("Height", height));
  let crops = new Map(CROP_SIDES.map(([side]) => [side, numberInput(-100, 99.99, 0.01)])), cropField = (side, label) => labelled(label, crops.get(side)), cropSet = fieldset(
    "Crop (%)",
    row(cropField("cropLeft", "Left"), cropField("cropRight", "Right")),
    row(cropField("cropTop", "Top"), cropField("cropBottom", "Bottom"))
  );
  cropSet.classList.add("dve-picture-crop");
  let lengths = new Map(CROP_SIDES.map(([side]) => [side, numberInput(-100, 100, 0.01)])), lengthField = (side, label) => labelled(label, lengths.get(side)), lengthSet = fieldset(
    "Crop from (in)",
    row(lengthField("cropLeft", "Left"), lengthField("cropRight", "Right")),
    row(lengthField("cropTop", "Top"), lengthField("cropBottom", "Bottom"))
  );
  lengthSet.classList.add("dve-picture-crop-length");
  let message = document.createElement("p");
  message.setAttribute("role", "alert");
  let cancel = document.createElement("button");
  cancel.type = "button", cancel.textContent = "Cancel";
  let apply = document.createElement("button");
  apply.type = "button", apply.className = "dve-dialog-primary", apply.textContent = "OK";
  let actions = dialogActions(cancel, apply);
  element.append(labelled("Alt text", alt), sizes, lockLabel, cropSet, lengthSet, message, actions);
  let locale = "en", position = -1, ratio = 1, whole = { widthPx: 1, heightPx: 1 }, initialCrop = { cropLeft: 0, cropTop: 0, cropRight: 0, cropBottom: 0 }, readCrop = () => {
    let crop = Object.fromEntries(
      CROP_SIDES.map(([side]) => [side, Number(crops.get(side).value || 0) / 100])
    );
    return isValidPictureCrop(crop) ? crop : void 0;
  }, cropChanged = (crop) => CROP_SIDES.some(([side]) => Math.abs(crop[side] - initialCrop[side]) > 1e-6), updateLegacyDescriptions = () => {
    cropSet.disabled ? (cropSet.setAttribute("aria-description", translate(locale, VML_CROP_REASON)), alt.setAttribute("aria-description", translate(locale, VML_EDIT_REASON))) : (cropSet.removeAttribute("aria-description"), alt.removeAttribute("aria-description"));
  }, validate = () => {
    let valid = cropSet.disabled || !!readCrop();
    return message.textContent = cropSet.disabled ? VML_CROP_REASON : valid ? "" : CROP_ERROR, localizeElement(message, locale), apply.disabled = !valid, valid;
  };
  width.addEventListener("input", () => {
    lock.checked && Number(width.value) > 0 && (height.value = String(Math.round(Number(width.value) * ratio)));
  }), height.addEventListener("input", () => {
    lock.checked && Number(height.value) > 0 && (width.value = String(Math.round(Number(height.value) / ratio)));
  });
  let axis = (side) => side === "cropLeft" || side === "cropRight" ? whole.widthPx : whole.heightPx, showLengths = () => {
    for (let [side] of CROP_SIDES)
      lengths.get(side).value = String(
        +((Number(crops.get(side).value) || 0) / 100 * (axis(side) / 96)).toFixed(2)
      );
  };
  for (let [side] of CROP_SIDES)
    lengths.get(side).addEventListener("input", () => {
      let inches = Number(lengths.get(side).value) || 0;
      crops.get(side).value = percent(inches * 96 / Math.max(1, axis(side))), cropChange(side);
    });
  let cropChange = (lengthSide) => {
    if (cropSet.disabled) return;
    lengthSide || showLengths();
    let crop = validate() && readCrop();
    if (!crop) return;
    let shownWidth = whole.widthPx * (1 - crop.cropLeft - crop.cropRight), shownHeight = whole.heightPx * (1 - crop.cropTop - crop.cropBottom);
    width.value = String(Math.max(16, Math.round(shownWidth))), height.value = String(Math.max(16, Math.round(shownHeight))), ratio = shownHeight / Math.max(1, shownWidth);
  };
  for (let input of crops.values()) input.addEventListener("input", () => cropChange());
  let close2 = () => {
    setDialogOpen(element, false), focusView(getView());
  }, submit = () => {
    let view = getView(), node = view?.state.doc.nodeAt(position);
    if (!view || !node || node.type !== schema.nodes.image) return close2();
    let crop = cropSet.disabled ? void 0 : readCrop();
    if (!cropSet.disabled && !crop) return void validate();
    let cropped = crop && isPictureNode(node) && cropChanged(crop) ? setPictureCrop(pictureOf(node), crop) : void 0, size = (input, current2) => (node.attrs.vmlFloat || node.attrs.vmlPicture) && input.value === String(Math.round(current2)) ? current2 : Math.max(16, Math.round(Number(input.value) || current2));
    view.dispatch(
      view.state.tr.setNodeMarkup(position, void 0, {
        ...node.attrs,
        ...alt.disabled || alt.value === node.attrs.altText ? {} : { altText: alt.value.trim() || null },
        widthPx: size(width, node.attrs.widthPx),
        heightPx: size(height, node.attrs.heightPx),
        ...cropped ? { pictureFill: JSON.stringify(cropped.pictureFill) } : {}
      })
    ), close2();
  };
  return cancel.addEventListener("click", close2), apply.addEventListener("click", submit), onDialogDismiss(element, close2), element.addEventListener("keydown", (event) => {
    event.key === "Enter" && event.target instanceof HTMLInputElement && (event.preventDefault(), submit());
  }), {
    element,
    open(pos, focus) {
      let node = getView()?.state.doc.nodeAt(pos);
      if (!node || node.type !== schema.nodes.image) return;
      position = pos, ratio = Number(node.attrs.heightPx) / Math.max(1, Number(node.attrs.widthPx)), alt.value = node.attrs.altText ?? "", width.value = String(Math.round(node.attrs.widthPx)), height.value = String(Math.round(node.attrs.heightPx)), cropSet.hidden = lengthSet.hidden = !isPictureNode(node), cropSet.disabled = lengthSet.disabled = alt.disabled = node.attrs.vmlFloat === true && !node.attrs.vmlPicture, updateLegacyDescriptions();
      let picture = pictureOf(node);
      initialCrop = pictureCropOf(picture), whole = uncroppedPictureSize(picture);
      for (let [side] of CROP_SIDES) crops.get(side).value = percent(initialCrop[side]);
      showLengths(), validate(), setDialogOpen(element, true), (cropSet.disabled ? width : focus === "crop" && !cropSet.hidden ? crops.get("cropLeft") : alt)?.focus();
    },
    close: close2,
    setLocale(next) {
      locale = next, localizeDialog(element, next), updateLegacyDescriptions();
    },
    get isOpen() {
      return isDialogOpen(element);
    }
  };
}
var ShapeTool = class {
  current;
  listeners = /* @__PURE__ */ new Set();
  get preset() {
    return this.current;
  }
  arm(preset) {
    this.current = preset;
    for (let listener of this.listeners) listener();
  }
  disarm() {
    if (this.current !== void 0) {
      this.current = void 0;
      for (let listener of this.listeners) listener();
    }
  }
  onChange(listener) {
    return this.listeners.add(listener), () => {
      this.listeners.delete(listener);
    };
  }
}, DRAG_THRESHOLD = 5, scaleOf = (element) => element.offsetWidth && element.getBoundingClientRect().width / element.offsetWidth || 1;
function paragraphAt(view, pos) {
  let $pos = view.state.doc.resolve(Math.min(pos, view.state.doc.content.size));
  for (let depth = $pos.depth; depth > 0; depth--) {
    if ($pos.node(depth).type.name !== "paragraph") continue;
    let dom = view.nodeDOM($pos.before(depth));
    return dom instanceof HTMLElement ? { element: dom, start: $pos.start(depth) } : void 0;
  }
}
function beginDrag(view, tool, preset, event) {
  let hit = view.posAtCoords({ left: event.clientX, top: event.clientY }), paragraph2 = hit && paragraphAt(view, hit.pos);
  if (!hit || !paragraph2) {
    tool.disarm();
    return;
  }
  let startX = event.clientX, startY = event.clientY, band = document.createElement("div");
  band.className = "dve-shape-rubber", band.hidden = true;
  let root = view.dom.getRootNode();
  (root instanceof ShadowRoot ? root : document.body).append(band);
  let rect = (clientX, clientY) => ({
    left: Math.min(startX, clientX),
    top: Math.min(startY, clientY),
    width: Math.abs(clientX - startX),
    height: Math.abs(clientY - startY)
  }), move = (moveEvent) => {
    let box = rect(moveEvent.clientX, moveEvent.clientY);
    band.hidden = box.width < DRAG_THRESHOLD && box.height < DRAG_THRESHOLD, Object.assign(band.style, {
      left: `${box.left}px`,
      top: `${box.top}px`,
      width: `${box.width}px`,
      height: `${box.height}px`
    });
  }, finish = (upEvent) => {
    if (window.removeEventListener("mousemove", move, true), window.removeEventListener("mouseup", finish, true), window.removeEventListener("keydown", cancel, true), band.remove(), !upEvent) return;
    let box = rect(upEvent.clientX, upEvent.clientY), bounds = paragraph2.element.getBoundingClientRect(), scale = scaleOf(paragraph2.element), dragged = box.width >= DRAG_THRESHOLD || box.height >= DRAG_THRESHOLD, directional = isDirectionalPreset(preset);
    insertDrawnShape(view, preset, paragraph2.start, {
      x: (box.left - bounds.left) / scale,
      y: (box.top - bounds.top) / scale,
      ...dragged ? {
        widthPx: box.width / scale,
        heightPx: directional ? box.height / scale : Math.max(box.height / scale, 4)
      } : {},
      ...dragged && directional && upEvent.clientX < startX ? { flipH: true } : {},
      ...dragged && directional && upEvent.clientY < startY ? { flipV: true } : {}
    }), tool.disarm(), view.focus();
  }, cancel = (keyEvent) => {
    keyEvent.key === "Escape" && (finish(void 0), tool.disarm());
  };
  window.addEventListener("mousemove", move, true), window.addEventListener("mouseup", finish, true), window.addEventListener("keydown", cancel, true);
}
function shapeDrawPlugin(tool) {
  return new Plugin({
    view: (view) => {
      let sync = () => view.dom.classList.toggle("dve-drawing-shape", tool.preset !== void 0);
      sync();
      let off = tool.onChange(sync);
      return {
        destroy: () => {
          off(), view.dom.classList.remove("dve-drawing-shape");
        }
      };
    },
    props: {
      handleDOMEvents: {
        mousedown: (view, event) => {
          let preset = tool.preset;
          return !preset || !view.editable || event.button !== 0 ? false : (event.preventDefault(), beginDrag(view, tool, preset, event), true);
        }
      },
      handleKeyDown: (_view, event) => event.key !== "Escape" || !tool.preset ? false : (tool.disarm(), true)
    }
  });
}
var EquationController = class {
  constructor(host) {
    this.host = host;
  }
  host;
  locale = "en";
  session;
  loading;
  setLocale(locale) {
    this.locale = locale;
  }
  load() {
    return this.loading ??= Promise.all([
      import('./equation-session-UW255BGD.js'),
      import('./equation-kit-PCML7D5A.js').then((kit) => kit.loadEquationKit())
    ]).then(
      ([{ EquationSession }]) => this.session = new EquationSession({
        view: () => this.host.view(),
        toolbar: () => this.host.toolbar(),
        locale: () => this.locale
      })
    ), this.loading;
  }
  fail = (cause) => this.host.reportError(cause instanceof Error ? cause : new Error(String(cause)));
  /** Alt+= inserts a new equation, as in Word. */
  plugins() {
    return [
      equationTrackPlugin(),
      keymap({
        "Alt-=": (_state, _dispatch, view) => !!view?.editable && this.handle({ type: "equation", key: "new" })
      })
    ];
  }
  handle(action) {
    return action.type !== "equation" ? false : (this.load().then((session) => session.handle(action), this.fail), true);
  }
  /** Shows the Equation tab and the equation editor while an equation is selected. */
  sync(focus = false) {
    if (this.session) return this.session.sync(focus);
    let view = this.host.view();
    if (view && selectedEquationPos(view.state) !== void 0)
      this.load().then((session) => session.sync(focus), this.fail);
    else {
      let toolbar = this.host.toolbar();
      toolbar && panelOf(toolbar, "equation") && setTabHidden(toolbar, "equation", "contextual", true);
    }
  }
  reset() {
    this.session?.reset();
  }
};
async function insertLocalDrawing(view, kind, locale, host, pendingMedia) {
  let parent = host.toolbar();
  if (!parent) return;
  let { doc, selection } = view.state, current2 = () => host.view() === view && view.editable && view.state.doc === doc && view.state.selection.eq(selection), t = (key3) => translate(locale, key3);
  try {
    let { pickLocalModelObject } = await import('./local-model-object-QBAMIITU.js');
    if (!parent.isConnected || !current2()) return;
    let item = await pickLocalModelObject(parent, kind, {
      heading: t(kind === "model3d" ? "3D Models" : "Object"),
      browse: t("Browse\u2026"),
      close: t("Close"),
      cancel: t("Cancel"),
      insert: t("Insert"),
      error: t("Could not insert the selected file.")
    });
    if (!item || !current2()) return;
    let previewType = "image/png", previewName = (host.newMediaPartName ?? newPicturePartName)(previewType), stem = previewName.slice(0, -4), payload = item.kind === "model3d" ? { kind: "model3d", partName: `${stem}.glb` } : {
      kind: "officePackage",
      partName: `${stem.replace(/^word\/media\//, "word/embeddings/")}.${item.format.extension}`,
      progId: item.format.progId
    }, previewBase64 = item.preview.split(",")[1];
    if (!previewBase64) throw new Error("Missing preview bytes");
    let previewBytes = Uint8Array.from(
      atob(previewBase64),
      (character) => character.charCodeAt(0)
    ), stage = (name, part) => {
      host.stageMedia?.(name, part), pendingMedia.set(name, part);
    };
    stage(payload.partName, {
      bytes: new Uint8Array(item.bytes),
      contentType: item.kind === "model3d" ? GLB_PART_CONTENT_TYPE : item.format.mime
    }), stage(previewName, { bytes: previewBytes, contentType: previewType });
    let size = Math.min(Math.max(16, host.contentWidth()), item.kind === "model3d" ? 192 : 96);
    insertPicture(view, {
      partName: previewName,
      relId: "",
      contentType: previewType,
      payload,
      widthPx: size,
      heightPx: size,
      altText: item.name,
      title: item.name
    }), focusView(view);
  } catch {
    host.reportError(new Error(t("Could not insert the selected file.")));
  }
}
var stamp = (bytes) => `${crc32(bytes) >>> 0}-${bytes.length}`, copied = /* @__PURE__ */ new Map();
function pictureCopyPlugin(host) {
  let base = DOMSerializer.fromSchema(schema), image = (node) => {
    let spec = base.nodes.image(node), bytes = node.attrs.partName && host.media(node.attrs.partName), attributes = spec[1];
    if (!bytes || !attributes["data-docx-image"]) return spec;
    let mark2 = stamp(bytes);
    return copied.set(mark2, bytes), ["img", { ...attributes, "data-rel-id": `${node.attrs.relId}#${mark2}` }];
  }, adopt = (node) => {
    let { relId, partName, contentType } = node.attrs, [id, mark2] = String(relId).split("#"), own = host.media(partName), make = (attrs) => node.type.create({ ...node.attrs, ...attrs }, null, node.marks);
    if (own && stamp(own) === mark2) return make({ relId: id });
    let bytes = copied.get(mark2);
    if (bytes)
      try {
        let known = !!PICTURE_TYPES[contentType], name = host.newMediaPartName(known ? contentType : "image/png"), next = known ? name : name.replace(/\.png$/, `.${/\.(\w{1,5})$/.exec(partName)?.[1] ?? "bin"}`), part = { bytes, contentType };
        return host.stageMedia(next, part), host.pendingMedia.set(next, part), make({ relId: "", sourcePartName: null, partName: next });
      } catch {
        return;
      }
  }, adoptAll = (fragment, lost) => {
    let nodes = [];
    return fragment.forEach((node) => {
      let next = node.type === schema.nodes.image && String(node.attrs.relId).includes("#") ? adopt(node) : node.isLeaf ? node : node.copy(adoptAll(node.content, lost));
      next ? nodes.push(next) : lost();
    }), Fragment.from(nodes);
  };
  return new Plugin({
    props: {
      clipboardSerializer: new DOMSerializer({ ...base.nodes, image }, base.marks),
      transformCopied: (slice) => (copied.clear(), slice),
      transformPasted: (slice, view) => {
        if (!view.editable) return slice;
        let missing = false, content = adoptAll(slice.content, () => {
          missing = true;
        });
        return missing && host.reportError(
          new Error(translate(host.locale(), "A picture could not be pasted: copy it again."))
        ), missing || !content.eq(slice.content) ? new Slice(content, slice.openStart, slice.openEnd) : slice;
      }
    }
  });
}
var REFERENCE_FIELDS = /* @__PURE__ */ new Set(["INDEX", "TOA", "BIBLIOGRAPHY", "CITATION"]);
function hasReferences(doc) {
  let found = false, codes = [];
  return doc.descendants((node) => {
    if (found) return false;
    if (node.type.name === "fieldMarker") {
      let { kind, code } = node.attrs;
      if (kind === "begin") codes.push("");
      else if (kind === "code") {
        let last = codes.length - 1, prior = codes[last];
        prior !== void 0 && prior.length <= 8192 && (codes[last] = prior + String(code ?? ""));
      } else if (kind === "separate" || kind === "end") {
        let instruction = kind === "end" ? codes.pop() : codes.at(-1);
        found = REFERENCE_FIELDS.has(fieldName(instruction ?? ""));
      }
    } else node.isInline && (found = node.marks.some(
      (mark2) => mark2.type.name === "field" && REFERENCE_FIELDS.has(fieldName(String(mark2.attrs.instr)))
    ));
    return !found;
  }), found;
}
function lazyPagination(model) {
  let laid, get = () => {
    if (laid) return laid;
    let current2 = model(), measurer = createCanvasMeasurer(), result = layoutDocumentModel(current2, measurer);
    return laid = {
      numbers: blockPageNumbers(current2, measurer, result),
      lookup: fieldPageLookup(current2, result)
    };
  };
  return { pageOf: (id) => get().numbers.get(id), pages: {
    get numPages() {
      return get().lookup.numPages;
    },
    at: (id, offset) => get().lookup.at(id, offset)
  } };
}
async function updateBodyFields(view, host, locale, fields) {
  let names = fields && new Set(fields.map((field2) => fieldName(field2.instr)));
  try {
    let original = view.state.doc, loaded3 = (names ? [...names].some((name) => REFERENCE_FIELDS.has(name)) : hasReferences(original)) ? await Promise.all([import('./controller-KP4Y2IJ5.js'), loadWordReferences()]) : void 0, instructions = (fields ?? editorFields(original)).map((field2) => field2.instr), pictures = instructions.some((instr) => /\\#/.test(instr)) ? await (await import('ooxml-core/docx/mail-merge')).loadNumberPicture() : void 0, tables = instructions.some((instr) => instr.trim().startsWith("=")) ? await loadFormulaTableReferences() : void 0;
    if (host.view() !== view || original !== view.state.doc || !view.editable) {
      host.reportError(new Error(translate(locale, "fieldUpdate.changed")));
      return;
    }
    let model = host.model(), tr = view.state.tr, checkpoint = tr.doc, readEdits = () => {
      checkpoint !== tr.doc && (model = docToModel(tr.doc, model, checkpoint), checkpoint = tr.doc);
    }, { pageOf, pages } = lazyPagination(() => model), fileName = host.fileName?.();
    if (refreshFieldResults(tr, pageOf, !1, model, {
      pages,
      now: /* @__PURE__ */ new Date(),
      ...pictures && { numberPicture: pictures },
      ...tables && { tableReferences: tables },
      ...fileName && { fileName },
      ...fields && { ranges: fields.map((field2) => field2.result ?? field2) }
    }), loaded3) {
      readEdits();
      let [{ refreshReferences }, references2] = loaded3;
      refreshReferences(references2, tr, model, locale);
    }
    if (!names || names.has("TOC"))
      for (let label of [void 0, "Figure", "Table", "Equation"])
        readEdits(), refreshTableOfContents(tr, model, void 0, label);
    tr.docChanged ? view.dispatch(closeHistory(tr)) : fields || host.reportError(new Error(translate(locale, "fieldUpdate.none")));
  } catch (error) {
    host.reportError(error instanceof Error ? error : new Error(String(error)));
  }
}
var fieldCodesKey = new PluginKey("dve-field-codes");
function selectedFields(state) {
  let { from, to } = state.selection;
  return fieldsInRange(editorFields(state.doc), from, to);
}
var showsCode = (display, field2) => display.all !== display.toggled.includes(field2.from);
function codeText(text) {
  let span = document.createElement("span");
  return span.className = "dve-field-code-text", span.textContent = text, span;
}
function codeDecorations(doc, display) {
  if (!display.all && !display.toggled.length) return DecorationSet.empty;
  let fields = editorFields(doc), hidden = (field2) => {
    for (let at = field2.parent; at !== void 0; at = fields[at]?.parent) {
      let outer = fields[at];
      if (showsCode(display, outer) && outer.result && field2.from >= outer.result.from && field2.to <= outer.result.to)
        return true;
    }
    return false;
  }, found = [];
  for (let field2 of fields)
    if (!(!showsCode(display, field2) || hidden(field2))) {
      if (field2.simple) {
        found.push(
          Decoration.widget(field2.from, () => codeText(`{ ${field2.instr} }`), {
            side: -1,
            key: `field-code:${field2.from}:${field2.instr}`
          }),
          Decoration.inline(field2.from, field2.to, { class: "dve-field-code-hidden" })
        );
        continue;
      }
      found.push(Decoration.node(field2.from, field2.from + 1, { class: "dve-field-code-open" }));
      for (let at of field2.codes)
        found.push(Decoration.node(at, at + 1, { class: "dve-field-code" }));
      field2.result && field2.result.from < field2.result.to && found.push(
        Decoration.inline(field2.result.from, field2.result.to, { class: "dve-field-code-hidden" })
      ), doc.nodeAt(field2.to - 1)?.attrs.kind === "end" && found.push(Decoration.node(field2.to - 1, field2.to, { class: "dve-field-code-close" }));
    }
  return DecorationSet.create(doc, found);
}
function fieldCodesPlugin(onDisplayChange) {
  return new Plugin({
    key: fieldCodesKey,
    state: {
      init: () => ({ all: false, toggled: [], decorations: DecorationSet.empty, version: 0 }),
      apply(tr, value, _old, state) {
        let meta = tr.getMeta(fieldCodesKey);
        if (!meta && !tr.docChanged) return value;
        let display = meta ?? {
          all: value.all,
          toggled: value.toggled.flatMap((pos) => {
            let mapped = tr.mapping.mapResult(pos, 1);
            return mapped.deleted ? [] : [mapped.pos];
          })
        };
        return {
          ...display,
          decorations: codeDecorations(state.doc, display),
          version: value.version + (meta ? 1 : 0)
        };
      }
    },
    props: { decorations: (state) => fieldCodesKey.getState(state)?.decorations },
    view: () => ({
      update(view, previous) {
        let before = fieldCodesKey.getState(previous), after = fieldCodesKey.getState(view.state);
        before && after && before.version !== after.version && onDisplayChange();
      }
    })
  });
}
function toggleFieldCodes(view, all) {
  let current2 = fieldCodesKey.getState(view.state);
  if (!current2) return false;
  let meta;
  if (all) meta = { all: !current2.all, toggled: [] };
  else {
    let starts = selectedFields(view.state).map((field2) => field2.from);
    if (!starts.length) return false;
    let show = current2.all === current2.toggled.includes(starts[0]), toggled = new Set(current2.toggled);
    for (let start2 of starts)
      show === current2.all ? toggled.delete(start2) : toggled.add(start2);
    meta = { all: current2.all, toggled: [...toggled] };
  }
  return view.dispatch(view.state.tr.setMeta(fieldCodesKey, meta).setMeta("addToHistory", false)), true;
}
function fieldCodeDisplay(state) {
  let current2 = state && fieldCodesKey.getState(state);
  if (!current2 || !current2.all && !current2.toggled.length) return;
  let toggled = /* @__PURE__ */ new Set();
  for (let pos of current2.toggled) {
    let $pos = state.doc.resolve(pos), id = $pos.parent.attrs.id;
    $pos.parent.isTextblock && id && toggled.add(fieldCodeKey(String(id), pos - $pos.start()));
  }
  return { all: current2.all, toggled };
}
function lockSelectedFields(view, locked) {
  if (!view.editable) return false;
  let tr = view.state.tr;
  return setFieldsLocked(tr, selectedFields(view.state), locked) ? (view.dispatch(closeHistory(tr)), true) : false;
}
function unlinkSelectedFields(view) {
  if (!view.editable) return false;
  let tr = view.state.tr;
  return unlinkFields(tr, selectedFields(view.state)) ? (view.dispatch(closeHistory(tr).scrollIntoView()), true) : false;
}
function updateSelected(host, view) {
  if (!view.editable) return false;
  let { from, to } = view.state.selection, fields = from <= 1 && to >= view.state.doc.content.size - 1 ? void 0 : selectedFields(view.state);
  return fields && !fields.length ? false : (host.update(view, fields), true);
}
function fieldPlugins(host) {
  return [
    fieldCodesPlugin(() => host.relayout()),
    keymap({
      F9: (_state, _dispatch, view) => view ? updateSelected(host, view) : false,
      "Shift-F9": (_state, _dispatch, view) => view ? toggleFieldCodes(view, false) : false,
      "Alt-F9": (_state, _dispatch, view) => view ? toggleFieldCodes(view, true) : false,
      "Mod-F11": (_state, _dispatch, view) => view ? lockSelectedFields(view, true) : false,
      "Mod-Shift-F11": (_state, _dispatch, view) => view ? lockSelectedFields(view, false) : false,
      "Mod-Shift-F9": (_state, _dispatch, view) => view ? unlinkSelectedFields(view) : false
    })
  ];
}

// src/docx/insert-controller.ts
var InsertController = class {
  constructor(host) {
    this.host = host;
    this.linkDialog = createLinkDialog({
      getView: () => host.view(),
      onError: (error) => host.reportError(error)
    }), this.pictureDialog = createPictureDialog(() => host.view()), this.pictureInput = document.createElement("input"), this.pictureInput.type = "file", this.pictureInput.accept = [...Object.keys(PICTURE_TYPES), "image/svg+xml"].join(","), this.pictureInput.hidden = true, this.pictureInput.className = "dve-picture-input", this.pictureInput.addEventListener("change", () => {
      this.insertSelectedPicture();
    }), this.compressDialog = lazyDialog(
      () => import('./picture-compress-dialog-5HD3HOUV.js').then(
        ({ createPictureCompressDialog }) => createPictureCompressDialog({
          view: () => host.view(),
          media: (partName) => host.mediaBytes?.(partName),
          newMediaPartName: (type) => (host.newMediaPartName ?? newPicturePartName)(type),
          stageMedia: (name, part) => host.stageMedia?.(name, part),
          pendingMedia: this.pendingMedia,
          refresh: () => host.refresh?.(),
          protection: () => this.host.model().protection,
          canEdit: () => !!host.view()?.editable,
          locale: () => this.locale,
          restoreFocus: () => focusView(host.view())
        })
      ),
      (error) => host.reportError(error)
    ), this.changeInput = document.createElement("input"), this.changeInput.type = "file", this.changeInput.accept = "image/png,image/jpeg,image/gif", this.changeInput.hidden = true, this.changeInput.className = "dve-picture-change-input", this.changeInput.addEventListener("change", () => {
      let file = this.changeInput.files?.[0];
      this.changeInput.value = "", file && this.changePicture(file);
    }), this.bulletInput = document.createElement("input"), this.bulletInput.type = "file", this.bulletInput.accept = Object.keys(PICTURE_TYPES).join(","), this.bulletInput.hidden = true, this.bulletInput.className = "dve-picture-bullet-input", this.bulletInput.addEventListener("change", () => {
      this.applySelectedPictureBullet();
    }), this.equations = new EquationController({
      view: () => host.view(),
      toolbar: () => host.toolbar(),
      reportError: (error) => host.reportError(error)
    }), this.smartArt = new SmartArtSlot({
      view: () => host.view(),
      contentWidth: () => host.contentWidth(),
      stage: (partName, part) => {
        this.pendingMedia.set(partName, part), host.stageMedia?.(partName, part);
      },
      reportError: (error) => host.reportError(error),
      refresh: () => host.refresh?.()
    });
  }
  host;
  linkDialog;
  pictureDialog;
  pictureInput;
  /** File chooser behind Picture Format > Change Picture > From a File. */
  changeInput;
  /** Picture Format > Compress Pictures, built on first use. */
  compressDialog;
  /** File chooser behind Bullets > Picture bullet. */
  bulletInput;
  /** Bytes for pictures inserted since the document was loaded; passed to save. */
  pendingMedia = /* @__PURE__ */ new Map();
  /** The shape Insert > Shapes armed for the next drag on the page. */
  shapeTool = new ShapeTool();
  /** Insert > SmartArt, SmartArt Design and the SmartArt text pane (loaded on first use). */
  smartArt;
  /** Insert New Equation (Alt+=), the Equation tab and the in-place equation editor. */
  equations;
  locale = "en";
  showHidden = false;
  showMarks = false;
  showGridlines = false;
  showRuler = false;
  showBookmarks = false;
  /** Handles the actions this controller owns; returns false for everything else. */
  handle(action) {
    let view = this.host.view(), editable2 = !!view?.editable;
    if (this.smartArt.handle(action) || this.equations.handle(action)) return true;
    if (action.type === "insertPicture")
      editable2 && this.pictureInput.click();
    else if (action.type === "insertScreenshot")
      view?.editable && this.insertScreenshot(view, action.clip);
    else if (action.type === "openSymbolGallery")
      view?.editable && this.insertSymbol(view);
    else if (action.type === "officeAddIns") {
      let toolbar = this.host.toolbar(), root = toolbar?.getRootNode();
      toolbar && root?.nodeType === 11 && openOfficeAddIns(
        root,
        action.mode,
        (label) => translateUiText(toolbar, label),
        "word",
        this.locale,
        () => loadWordAddInSelection(() => this.host.view()),
        syncInstalledRibbonTabs
      );
    } else if (action.type === "insertIcon")
      view?.editable && this.insertIcon(view);
    else if (action.type === "insertLocalDrawing")
      view?.editable && insertLocalDrawing(view, action.kind, this.locale, this.host, this.pendingMedia);
    else if (action.type === "insertWordArt")
      view?.editable && this.insertWordArt(view);
    else if (action.type === "pictureBullet")
      editable2 && this.bulletInput.click();
    else if (action.type === "insertContentControl") {
      let tr = view?.editable && insertContentControl(view.state, action.value);
      view && tr && view.dispatch(tr.scrollIntoView()), focusView(view);
    } else if (action.type === "drawShape")
      editable2 && this.shapeTool.arm(action.preset);
    else if (action.type === "shape")
      view && this.runShapeAction(view, action), focusView(view);
    else if (action.type === "chart" && action.key !== "format")
      view && import('./chart-commands-Y3K4FHBW.js').then(({ runChartAction }) => runChartAction(view, action)), focusView(view);
    else if (action.type === "insertEquation")
      this.equations.handle({ type: "equation", key: "builtIn", value: action.id });
    else if (action.type === "link")
      editable2 && this.linkDialog.open();
    else if (action.type === "formatPicture") {
      let selection = view?.state.selection;
      editable2 && selection instanceof NodeSelection && selection.node.type.name === "image" && !selection.node.attrs.payload && this.pictureDialog.open(selection.from);
    } else if (action.type === "picture" && action.key === "changePicture")
      action.value === "file" ? this.changeInput.click() : this.changePicture();
    else if (action.type === "picture" && action.key === "compress")
      editable2 && view && selectedPicturePos(view.state) !== void 0 && this.compressDialog.open();
    else if (action.type === "picture") {
      let pos = view && selectedPicturePos(view.state);
      if (!view || !editable2 || pos === void 0) return true;
      if (action.key === "crop")
        isCropping(pos) ? endCropMode() : startCropMode(view, pos) || this.pictureDialog.open(pos, "crop");
      else if (action.key === "cropToShape") {
        endCropMode();
        let anchor = this.host.toolbar()?.querySelector(
          '[data-localearialabel="Crop to Shape"], [aria-label="Crop to Shape"]'
        );
        anchor && openShapePicker(
          anchor,
          (preset) => {
            setPictureShapeAt(view, pos, preset), focusView(view);
          },
          closeRibbonPopover
        );
      } else action.key === "aspectRatio" ? (endCropMode(), cropPictureToAspectAt(view, pos, action.value), focusView(view)) : action.key === "format" ? (endCropMode(), formatPictureAt(view, pos, action.edit), focusView(view)) : action.key === "graphicsFill" ? this.graphicsFill(view, pos) : (setPictureWrap(view, action.value), focusView(view));
    } else if (action.type === "characterStyle")
      view?.editable && applyCharacterStyle(view, action.value, this.host.model()), focusView(view);
    else if (action.type === "showHidden") this.setShowHidden(!this.showHidden);
    else if (action.type === "ruler")
      this.showRuler = !this.showRuler, this.syncPaper();
    else if (action.type === "gridlines")
      this.showGridlines = !this.showGridlines, this.syncPaper();
    else if (action.type === "showMarks")
      this.showMarks = !this.showMarks, this.syncPaper();
    else if (action.type === "toc") {
      if (!view || !editable2) return true;
      try {
        action.key === "figures" ? insertTableOfContents(view, this.host.model(), void 0, 3, action.label ?? "Figure") : action.key === "updateFigures" ? (action.label ? [action.label] : ["Figure", "Table", "Equation"]).filter(
          (label) => updateTableOfContents(view, this.host.model(), void 0, label)
        ).length || this.host.reportError(new Error("This document has no table of figures to update.")) : action.key === "insert" ? insertTableOfContents(view, this.host.model(), void 0, action.levels ?? 3) : action.key === "remove" ? removeTableOfContents(view, this.host.model()) || this.host.reportError(new Error("This document has no table of contents to remove.")) : action.key === "fields" ? this.updateFields(view, action.selection ? selectedFields(view.state) : void 0) : updateTableOfContents(view, this.host.model()) || this.host.reportError(new Error("This document has no table of contents to update."));
      } catch (error) {
        this.host.reportError(error instanceof Error ? error : new Error(String(error)));
      }
      focusView(view);
    } else return false;
    return true;
  }
  /** Ctrl+K opens the link dialog; Ctrl/Cmd+Click follows a link like Word. */
  plugins() {
    return [
      shapeDrawPlugin(this.shapeTool),
      pageAnchorPlugin(),
      groupMemberPlugin(),
      ...this.equations.plugins(),
      wordPicturesPlugin(this.host, this.pendingMedia, (view, html, text, fallback) => {
        let pictures = stageWordPictures(view, html, fallback) ?? [];
        pastePayload(view, { html, text, pictures }, "source");
      }),
      pictureCopyPlugin({
        ...this.pictureChangeHost(),
        media: (partName) => this.host.mediaBytes?.(partName)
      }),
      pictureClipboardPlugin(
        (view) => view === this.host.view(),
        (file) => this.insertPictureFile(file)
      ),
      keymap({
        [INSERT_LINK_BINDING]: (_state, _dispatch, view) => (view?.editable && this.linkDialog.open(), true)
      }),
      ...fieldPlugins({
        update: (view, fields) => {
          this.updateFields(view, fields);
        },
        relayout: () => this.host.relayout?.()
      })
    ];
  }
  runShapeAction(view, action) {
    let { key: key3, value } = action;
    key3 === "fill" ? setShapeFill(view, String(value)) : key3 === "outline" ? setShapeOutline(view, String(value)) : key3 === "weight" ? setShapeWeight(view, Number(value)) : key3 === "width" ? setShapeSize(view, Number(value) * 96, void 0) : key3 === "height" ? setShapeSize(view, void 0, Number(value) * 96) : key3 === "wrap" && setShapeWrap(view, String(value));
  }
  /** Update Field for `fields` of `view`, or for every field of the body. */
  updateFields(view, fields) {
    return updateBodyFields(view, this.host, this.locale, fields);
  }
  handleClick(view, pos, event) {
    return (event.ctrlKey || event.metaKey) && followLinkAt(view, pos);
  }
  /** Media bytes for rendering: pictures inserted in this session first, then the loaded package. */
  media(partName, loaded3) {
    return this.pendingMedia.get(partName)?.bytes ?? loaded3?.get(partName);
  }
  reset() {
    this.shapeTool.disarm(), endCropMode(), this.pendingMedia.clear(), this.smartArt.reset(), this.equations.reset(), this.linkDialog.isOpen && this.linkDialog.close(), this.pictureDialog.isOpen && this.pictureDialog.close(), this.compressDialog.close();
  }
  setLocale(locale) {
    this.locale = locale, this.linkDialog.setLocale(locale), this.pictureDialog.setLocale(locale), this.compressDialog.setLocale(locale), this.smartArt.setLocale(locale), this.equations.setLocale(locale), this.pictureInput.setAttribute("aria-label", translate(locale, "Insert picture")), this.bulletInput.setAttribute("aria-label", translate(locale, "Picture bullet..."));
  }
  /** Word's Show bookmarks (File > Options > Advanced): brackets around each bookmark. */
  get bookmarksShown() {
    return this.showBookmarks;
  }
  setShowBookmarks(show) {
    this.showBookmarks = show, this.syncPaper();
  }
  /** Re-applies the hidden-text display state after the paper is rebuilt. */
  syncPaper() {
    let paper = this.host.paper();
    paper && (paper.toggleAttribute("data-show-hidden", this.showHidden), paper.toggleAttribute("data-show-marks", this.showMarks), paper.toggleAttribute("data-show-gridlines", this.showGridlines), paper.toggleAttribute("data-show-bookmarks", this.showBookmarks), this.syncRulerElement(paper)), this.host.toolbar()?.querySelector(
      '[aria-label="Show paragraph marks"], [data-localearialabel="Show paragraph marks"]'
    )?.setAttribute("aria-pressed", String(this.showMarks)), this.host.toolbar()?.querySelector('[aria-label="Gridlines"], [data-localearialabel="Gridlines"]')?.setAttribute("aria-pressed", String(this.showGridlines)), this.host.toolbar()?.querySelector('[aria-label="Show hidden text"], [data-localearialabel="Show hidden text"]')?.setAttribute("aria-pressed", String(this.showHidden));
  }
  /** The ruler sits above the page in the canvas while View > Ruler is on. */
  syncRulerElement(paper) {
    let canvas = paper.parentElement, existing = canvas?.querySelector(".dve-ruler");
    this.showRuler && canvas && !existing ? canvas.insertBefore(
      createRuler((change) => this.applyRulerChange(change)),
      paper
    ) : this.showRuler || existing?.remove(), this.host.toolbar()?.parentElement?.querySelector('[aria-label="Ruler"], [data-localearialabel="Ruler"]')?.setAttribute("aria-pressed", String(this.showRuler));
    let view = this.host.view(), toolbar = this.host.toolbar();
    this.showRuler && view && toolbar && syncRuler(toolbar, view, this.host.model());
  }
  applyRulerChange(change) {
    let view = this.host.view(), toolbar = this.host.toolbar();
    view && Object.keys(change).length && applyParagraphFormat(view, change), view && toolbar && syncRuler(toolbar, view, this.host.model()), focusView(view);
  }
  setShowHidden(show) {
    this.showHidden = show, this.syncPaper();
  }
  async insertSymbol(view) {
    let host = this.host.toolbar();
    if (!host) return;
    let symbol = await pickOfficeSymbol(host, {
      heading: translate(this.locale, "Symbol"),
      close: translate(this.locale, "Close"),
      font: translate(this.locale, "Font")
    });
    symbol && this.host.view() === view && view.editable && (insertPlainText(view, symbol), focusView(view));
  }
  async insertIcon(view) {
    let host = this.host.toolbar();
    if (!host) return;
    let t = (label) => translate(this.locale, label), icons = await pickOfficeIcon(host, {
      heading: t("Icons"),
      search: t("Search icons"),
      color: t("Icon color"),
      empty: t("No matching icons."),
      cancel: t("Cancel"),
      insert: t("Insert"),
      close: t("Close")
    });
    this.host.view() === view && view.editable && await this.insertPictureFiles(
      icons.map((icon2) => new File([icon2.svg], `${icon2.name}.svg`, { type: "image/svg+xml" }))
    );
  }
  async graphicsFill(view, pos) {
    let host = this.host.toolbar(), node = view.state.doc.nodeAt(pos);
    if (!host || !node?.attrs.svgPartName) return;
    let t = (label) => translate(this.locale, label), { pickGraphicsFill } = await import('./graphics-fill-H5NCM6MJ.js');
    if (this.host.view() !== view || !view.editable) return;
    let patch = await pickGraphicsFill(host, pictureOf(node).pictureFill?.effects, {
      heading: t("Graphics Fill"),
      color: t("Color"),
      reset: t("No Recolor"),
      cancel: t("Cancel"),
      close: t("Close"),
      apply: t("OK")
    });
    !patch || this.host.view() !== view || !view.editable || selectedPicturePos(view.state) === pos && view.state.doc.nodeAt(pos) === node && setGraphicsFillAt(view, pos, patch);
  }
  async insertWordArt(view) {
    let host = this.host.toolbar();
    if (!host) return;
    let t = (label) => translate(this.locale, label), box = selectedTextBox(view.state), current2 = box?.settings.wordArt ? box : void 0, currentNode = current2 ? view.state.doc.nodeAt(current2.pos) : void 0, { pickWordArt } = await import('./word-art-picker-VNWQQQAR.js');
    if (this.host.view() !== view || !view.editable) return;
    let selected = await pickWordArt(
      host,
      {
        heading: t("WordArt"),
        text: t("WordArt text"),
        placeholder: t("Your text here"),
        style: (index) => `${t("WordArt style")} ${index}`,
        transform: t("Transform"),
        preview: t("Preview"),
        locale: this.locale,
        confirm: t(current2 ? "OK" : "Insert"),
        cancel: t("Cancel"),
        close: t("Close")
      },
      current2?.settings.wordArt ? { text: current2.settings.lines.join(" "), style: current2.settings.wordArt } : void 0
    );
    if (!(!selected || this.host.view() !== view || !view.editable)) {
      if (current2) {
        view.state.doc.nodeAt(current2.pos) === currentNode && updateTextBox(view, current2.pos, {
          ...current2.settings,
          lines: [selected.text],
          wordArt: selected.style
        });
        return;
      }
      insertTextBox(view, {
        lines: [selected.text],
        widthPx: Math.min(550, Math.max(180, selected.text.length * 22 + 26)),
        heightPx: selected.style.warp ? 115 : 70,
        border: false,
        wordArt: selected.style
      });
    }
  }
  async insertScreenshot(view, clip2) {
    let parent = this.host.toolbar() ?? this.host.paper();
    if (!parent) return;
    let selection = view.state.selection, t = (key3) => translate(this.locale, key3);
    try {
      let file = await captureScreenshotFile(
        parent,
        t("Screenshot"),
        clip2 ? {
          heading: t("Screen Clipping"),
          close: t("Close"),
          cancel: t("Cancel"),
          insert: t("Insert"),
          x: "X",
          y: "Y",
          width: t("Width"),
          height: t("Height")
        } : void 0
      );
      file && this.host.view() === view && view.editable && selection.eq(view.state.selection) && await this.insertPictureFile(file);
    } catch (cause) {
      this.host.reportError(cause instanceof Error ? cause : new Error(String(cause)));
    }
  }
  /** Change Picture to `file`, or to the picture on the clipboard. */
  async changePicture(file) {
    let chosen = this.host.view()?.state;
    try {
      let command = await import('./picture-change-CJNYNTO7.js'), host = this.pictureChangeHost();
      await (file ? command.changePicture(host, file, chosen) : command.changePictureFromClipboard(host, chosen));
    } catch (cause) {
      this.host.reportError(cause instanceof Error ? cause : new Error(String(cause)));
    }
  }
  pictureChangeHost() {
    return {
      view: () => this.host.view(),
      locale: () => this.locale,
      protection: () => this.host.model().protection,
      newMediaPartName: (type) => (this.host.newMediaPartName ?? newPicturePartName)(type),
      stageMedia: (name, part) => this.host.stageMedia?.(name, part),
      pendingMedia: this.pendingMedia,
      reportError: (error) => this.host.reportError(error),
      refresh: () => this.host.refresh?.()
    };
  }
  async insertSelectedPicture() {
    let file = this.pictureInput.files?.[0];
    this.pictureInput.value = "", file && await this.insertPictureFile(file);
  }
  async applySelectedPictureBullet() {
    let file = this.bulletInput.files?.[0];
    this.bulletInput.value = "", file && await this.applyPictureBulletFile(file);
  }
  /** Stages `file` as a new picture bullet and starts a list that uses it. */
  async applyPictureBulletFile(file) {
    let view = this.host.view();
    if (!view?.editable) return false;
    try {
      let contentType = file.type.toLowerCase();
      if (!PICTURE_TYPES[contentType])
        throw new Error("Choose a PNG, JPEG, GIF or BMP picture for a picture bullet.");
      let bytes = await readBytes(file);
      if (this.host.view() !== view || !view.editable) return !1;
      let partName = (this.host.newMediaPartName ?? newPicturePartName)(contentType), part = { bytes, contentType };
      return this.host.stageMedia?.(partName, part), this.pendingMedia.set(partName, part), applyPictureBulletList(view, this.host.model(), { partName, contentType }), this.host.refresh?.(), focusView(view), !0;
    } catch (cause) {
      return this.host.reportError(cause instanceof Error ? cause : new Error(String(cause))), false;
    }
  }
  /** Stages `file` and inserts it at the selection; false when it could not be inserted. */
  insertPictureFile(file) {
    return this.insertPictureFiles([file]);
  }
  async insertPictureFiles(files) {
    let view = this.host.view();
    if (!view?.editable || !files.length) return false;
    let { doc, selection } = view.state;
    try {
      let staged = await Promise.all(
        files.map(
          (file) => stagePicture(file, this.host.contentWidth(), this.host.newMediaPartName)
        )
      );
      if (this.host.view() !== view || view.isDestroyed || !view.editable || view.state.doc !== doc || !selection.eq(view.state.selection))
        return !1;
      for (let { image, media, svg } of staged)
        this.host.stageMedia?.(image.partName, media), this.pendingMedia.set(image.partName, media), svg && image.svgPartName && (this.host.stageMedia?.(image.svgPartName, svg), this.pendingMedia.set(image.svgPartName, svg));
      let inserted = insertPictures(
        view,
        staged.map(({ image }) => image)
      );
      return focusView(view), inserted;
    } catch (cause) {
      return this.host.reportError(cause instanceof Error ? cause : new Error(String(cause))), false;
    }
  }
};
function selectionRangeOf(core) {
  let state = core.view?.state;
  return state ? selectionRange(state.doc, state.selection.from, state.selection.to, core.model) ?? null : null;
}
function textSelection(core) {
  let selection = core.view?.state.selection;
  return selection ? { from: selection.from, to: selection.to } : null;
}
function focusText(core, range) {
  let view = core.view;
  if (view) {
    if (range) {
      let { doc } = view.state, at = (position) => doc.resolve(Math.max(0, Math.min(position, doc.content.size))), selection = TextSelection.between(at(range.from), at(range.to));
      view.dispatch(view.state.tr.setSelection(selection).scrollIntoView());
    }
    view.focus();
  }
}

// src/docx/page-sync.ts
var PageTracker = class {
  constructor(target) {
    this.target = target;
  }
  target;
  last;
  report(status) {
    status && (this.last?.page === status.current && this.last.pageCount === status.total || (this.last = { page: status.current, pageCount: status.total }, emit(this.target, "page-change", { ...this.last })));
  }
};
function syncPageState(core) {
  let { printLayout, navigator: navigator2 } = core.shell, active2 = core.pages.viewMode === "print", status = active2 ? printLayout?.pageStatus() ?? null : null;
  navigator2?.sync({ active: active2, status, locale: core.locale }), core.pageTracker.report(status);
}

// src/docx/watermark-picture.ts
var PX_TO_PT = 0.75;
async function stageWatermarkPicture(file, partNameFor, stage) {
  let contentType = file.type.toLowerCase();
  if (!PICTURE_TYPES[contentType])
    throw new Error("Choose a PNG, JPEG, GIF or BMP picture for the watermark.");
  let bytes = await readBytes(file), size = await pictureSize(file), partName = partNameFor(contentType);
  stage(partName, { bytes, contentType });
  let title = file.name.replace(/\.[^.]+$/, "");
  return {
    partName,
    contentType,
    widthPt: Math.max(1, size.width) * PX_TO_PT,
    heightPt: Math.max(1, size.height) * PX_TO_PT,
    ...title ? { title } : {}
  };
}
async function watermarkPictureSize(bytes, contentType) {
  if (!bytes) return;
  let size = await pictureSize(new Blob([bytes], { type: contentType })).catch(
    () => {
    }
  );
  return size && size.width > 0 ? { widthPt: size.width * PX_TO_PT, heightPt: size.height * PX_TO_PT } : void 0;
}

// src/docx/proofing-options.ts
var WORD_PROOFING_DEFAULTS = {
  spellCheck: true,
  smartQuotes: true,
  autoLists: true,
  dashes: true,
  fractions: true,
  symbols: true,
  commonTypos: true
};
function isWordProofingKey(key3) {
  return Object.hasOwn(WORD_PROOFING_DEFAULTS, key3);
}
function commentRuleAllows(rule, commentAuthor, currentAuthor) {
  return rule === "any" || rule === "own" && commentAuthor !== void 0 && commentAuthor === currentAuthor;
}
function resolveWordCustomization(customization) {
  let capabilities = customization?.capabilities, set = (map) => new Set(capabilityHiddenActions(capabilities, map)), configuredTabs = hiddenRibbonTabs(customization?.ribbon), forced = customization?.forceTrackChanges, hiddenTabs = configuredTabs.has("table") ? /* @__PURE__ */ new Set([...configuredTabs, "table-design", "table-layout"]) : configuredTabs;
  return {
    canEdit: isCapabilityEnabled(capabilities, "edit"),
    hiddenActions: capabilityHiddenActions(capabilities, WORD_CAPABILITY_ACTIONS),
    fileCommands: set(WORD_CAPABILITY_FILE_COMMANDS),
    backstagePages: set(WORD_CAPABILITY_BACKSTAGE_PAGES),
    shortcuts: set(WORD_CAPABILITY_SHORTCUTS),
    menuItems: set(WORD_CAPABILITY_MENU_ITEMS),
    blockCopy: !isCapabilityEnabled(capabilities, "copy"),
    extraPages: customization?.backstage?.extraPages ?? [],
    menuCommands: customization?.contextMenu?.extraCommands ?? [],
    hiddenTabs,
    fileHidden: hiddenTabs.has(FILE_RIBBON_TAB),
    fontFamilies: hostFontFamilies(customization?.fontFamilies),
    comments: {
      resolve: customization?.comments?.resolve ?? "any",
      delete: customization?.comments?.delete ?? "any"
    },
    headerFooterCues: customization?.headerFooterCues === true,
    revisions: resolveRevisionPolicy(customization?.revisions),
    forceTrackChanges: forced === true || typeof forced == "object" && forced !== null,
    restoreTrackingOnSave: typeof forced == "object" && forced?.restoreOnSave === true
  };
}
function hostFontFamilies(value) {
  let families = (value ?? []).map((family) => family.trim()).filter(Boolean);
  return families.length ? families : void 0;
}
var EMPTY_WORD_CUSTOMIZATION = resolveWordCustomization();

// src/docx/search-panel-options.ts
var SPECIAL_CODES = [
  ["Paragraph Mark", "^p"],
  ["Tab Character", "^t"],
  ["Any Character", "^?"],
  ["Any Digit", "^#"],
  ["Any Letter", "^$"],
  ["Caret Character", "^^"],
  ["Manual Line Break", "^l"],
  ["Page Break", "^m"],
  ["Em Dash", "^+"],
  ["En Dash", "^="],
  ["Optional Hyphen", "^-"],
  ["Nonbreaking Hyphen", "^~"],
  ["Nonbreaking Space", "^s"],
  ["White Space", "^w"]
], OPTION_LABELS = [
  ["wholeWords", "Find whole words only"],
  ["wildcards", "Use wildcards"],
  ["matchPrefix", "Match prefix"],
  ["matchSuffix", "Match suffix"],
  ["ignorePunctuation", "Ignore punctuation characters"],
  ["ignoreWhitespace", "Ignore white-space characters"]
], WILDCARD_DISABLED = /* @__PURE__ */ new Set([
  "wholeWords",
  "matchPrefix",
  "matchSuffix",
  "ignorePunctuation",
  "ignoreWhitespace"
]), HEADER_FOOTER_NAMES = {
  header: { default: "Header", first: "First page header", even: "Even page header" },
  footer: { default: "Footer", first: "First page footer", even: "Even page footer" }
};
function headerFooterStoryName(locale, kind, slot2, sectionIndex) {
  let name = translate(locale, HEADER_FOOTER_NAMES[kind][slot2 ?? "default"]);
  return sectionIndex === void 0 ? name : `${name} ${translateTemplate(locale, "-Section {section}-", { section: sectionIndex + 1 })}`;
}
function storyLabel(locale, story) {
  if (!story) return "";
  switch (story.kind) {
    case "main":
      return translate(locale, "Main Document");
    case "footnote":
      return translate(locale, "Footnotes");
    case "endnote":
      return translate(locale, "Endnotes");
    case "comment":
      return translate(locale, "Comments");
    case "textBoxes":
      return translate(locale, "Text Boxes");
    default:
      return headerFooterStoryName(locale, story.kind, story.slot, story.sectionIndex ?? 0);
  }
}
var SCOPE_NAMES = {
  all: "Entire document",
  main: "Main Document",
  headersFooters: "Headers and Footers",
  comments: "Comments",
  footnotes: "Footnotes",
  endnotes: "Endnotes",
  textBoxes: "Text Boxes"
};
function scopeLabel(locale, scope) {
  return translate(locale, SCOPE_NAMES[scope]);
}

// src/docx/print-story-cues.ts
var HEADER_FOOTER_CUES = "dve-print-header-footer-cues", CUE = "dve-print-story-cue";
function px2(value) {
  let number2 = Number.parseFloat(value ?? "");
  return Number.isFinite(number2) ? number2 : 0;
}
function edges(sheet) {
  let height = sheet.offsetHeight || px2(sheet.style.height), header = sheet.querySelector(":scope > .dve-print-header"), footer = sheet.querySelector(":scope > .dve-print-footer"), marginTop = px2(sheet.dataset.marginTop), marginBottom = px2(sheet.dataset.marginBottom), headerBottom = header ? px2(header.style.top) + px2(header.style.height) : 0, footerTop = footer ? height - px2(footer.style.bottom) - px2(footer.style.height) : height;
  return {
    header: Math.max(marginTop, headerBottom),
    footer: Math.min(height - marginBottom, footerTop)
  };
}
function cue(kind, label, top, left, active2) {
  let line = document.createElement("div");
  line.className = CUE, line.dataset.kind = kind, line.toggleAttribute("data-active", active2), line.setAttribute("aria-hidden", "true"), line.style.top = `${top}px`;
  let tab = document.createElement("span");
  return tab.className = `${CUE}-label`, tab.textContent = label, tab.style.left = `${left}px`, line.append(tab), line;
}
function addStoryCues(sheet, model, locale, open2) {
  if (!sheet.dataset.sectionIndex || sheet.querySelector(`:scope > .${CUE}`)) return;
  let sectionIndex = Number(sheet.dataset.sectionIndex), slot2 = sheet.dataset.headerFooterSlot ?? "default", sections = model.sections?.length ?? 1, left = px2(sheet.dataset.marginLeft), { header, footer } = edges(sheet), name = (kind) => headerFooterStoryName(locale, kind, slot2, sections > 1 ? sectionIndex : void 0), here = open2?.sheet === sheet;
  sheet.append(
    cue("header", name("header"), header, left, here && open2?.kind === "headers"),
    cue("footer", name("footer"), footer, left, here && open2?.kind === "footers")
  );
}
function removeStoryCues(root) {
  for (let element of root.querySelectorAll(`.${CUE}`)) element.remove();
}

// src/docx/view-options.ts
var ViewOptions = class {
  showThumbnails = false;
  showToolbar = true;
  proofing = { ...WORD_PROOFING_DEFAULTS };
  /** File > Options > Display: Update fields before printing (Word's default is off). */
  updateFieldsBeforePrint = false;
  /** The host's Read Aloud options (`readAloud`); none keeps the defaults. */
  readAloud = null;
  hiddenActions = [];
  /** The host's `customization` object, as given. */
  customizationInput = null;
  /** `customizationInput` resolved for the render sites. */
  customization = EMPTY_WORD_CUSTOMIZATION;
};
function applyViewOptions(core) {
  let { toolbar, navigator: navigator2, printLayout } = core.shell, { showThumbnails, showToolbar, hiddenActions, customization } = core.viewOptions;
  navigator2?.setOpen(showThumbnails), printLayout?.element.classList.toggle(HEADER_FOOTER_CUES, customization.headerFooterCues), toolbar && (setFontFamilyItems(toolbar, customization.fontFamilies), applyRibbonVisibility(
    toolbar,
    showToolbar,
    mergeHiddenActions(hiddenActions, customization.hiddenActions)
  ), applyHostRibbonTabs(toolbar, customization.hiddenTabs), findLocalizedControl(toolbar, "Page thumbnails")?.setAttribute(
    "aria-pressed",
    String(showThumbnails)
  ));
}

// src/docx/read-aloud.ts
function readAloudAvailable() {
  return typeof speechSynthesis < "u" && typeof SpeechSynthesisUtterance < "u";
}
function textToRead(view) {
  let { doc, selection } = view.state, from = selection.from, to = selection.empty ? doc.content.size : selection.to;
  return doc.textBetween(from, to, `
`, " ").trim();
}
var current, shared = {};
function isReadingAloud(owner) {
  return current !== void 0 && (owner === void 0 || current.owner === owner);
}
function stopReadAloud(owner = shared) {
  let playback = current;
  if (!playback || playback.owner !== owner) return false;
  current = void 0;
  try {
    speechSynthesis.cancel();
  } catch {
  }
  return playback.onChange(false), true;
}
function startReadAloud(owner, text, onChange, onError) {
  if (!readAloudAvailable()) return "unsupported";
  if (!text) return "empty";
  current && stopReadAloud(current.owner);
  let utterance = new SpeechSynthesisUtterance(text), playback = { owner, onChange }, finish = (failure) => {
    if (current !== playback) return;
    current = void 0, onChange(false);
    let reason = failure?.error;
    failure && reason !== "canceled" && reason !== "interrupted" && onError?.("error");
  };
  utterance.addEventListener("end", () => finish(void 0)), utterance.addEventListener("error", (event) => finish(event ?? {})), current = playback;
  try {
    speechSynthesis.speak(utterance);
  } catch {
    return current = void 0, onError?.("error"), "error";
  }
  return onChange(true), "started";
}

// src/docx/read-aloud-session.ts
var ReadAloudSession = class {
  constructor(core) {
    this.core = core;
  }
  core;
  lastIssue = null;
  get playing() {
    return isReadingAloud(this);
  }
  /** The last problem, or `unsupported` while the browser has no speech synthesis. */
  get issue() {
    return this.lastIssue ?? (readAloudAvailable() ? null : "unsupported");
  }
  /** True when a request can play now: speech exists and a document is on screen. */
  get available() {
    return readAloudAvailable() && !!this.core.targetView() && !this.core.loading;
  }
  /** Reads the selection, or the caret to the end, restarting if it is already reading. */
  start() {
    let view = this.core.targetView();
    stopReadAloud(this);
    let result = !view || this.core.loading ? "empty" : startReadAloud(
      this,
      textToRead(view),
      () => this.changed(),
      (issue) => this.report(issue)
    );
    return this.lastIssue = result === "started" ? null : result, this.changed(), result;
  }
  /** Stops this editor's playback and clears its problem. Returns whether it was playing. */
  stop() {
    let was = stopReadAloud(this);
    return this.lastIssue !== null && (this.lastIssue = null, this.changed()), was;
  }
  /** The document was edited: stops only when the host chose `readAloud.stopOnEdit`. */
  documentEdited() {
    this.core.viewOptions.readAloud?.stopOnEdit === true && this.stop();
  }
  /** Starts, or stops when already playing. Returns whether it is playing now. */
  toggle() {
    return this.stop() ? false : this.start() === "started";
  }
  report(issue) {
    this.lastIssue = issue, this.changed();
  }
  changed() {
    let { toolbar } = this.core.shell;
    toolbar && findLocalizedControl(toolbar, "Read aloud")?.setAttribute(
      "aria-pressed",
      String(this.playing)
    ), this.core.element.dispatchEvent(new CustomEvent("editor-state-change"));
  }
};
var DocxEmbeddedFonts = class {
  #set;
  #fonts;
  #generation = 0;
  /** The families the open document embeds, so no webfont is requested for them. */
  families = [];
  /**
   * Replaces the faces of the previous document with those of `model`. Never rejects: a face
   * the browser cannot parse is skipped and its family falls back as before.
   */
  async load(doc, model, target) {
    this.dispose();
    let generation = ++this.#generation, set = target ?? doc?.fonts;
    if (!set || typeof FontFace > "u" || !model.embeddedFonts?.length) return [];
    set !== this.#set && (this.#fonts?.dispose(), this.#set = set, this.#fonts = createHostFonts(set, { announce: false }));
    let files = [];
    try {
      files = await embeddedFontFiles(model);
    } catch {
    }
    if (generation !== this.#generation || !this.#fonts) return [];
    let { families } = await this.#fonts.set(files);
    return generation !== this.#generation ? [] : (this.families = families, this.families);
  }
  /** Removes this editor's embedded faces from the font set. Idempotent. */
  dispose() {
    this.#generation++, this.#fonts?.set(null), this.families = [];
  }
};

// src/docx/font-downloads.ts
var FONT_DOWNLOADS_KEY = "ooxml.docx.allowFontDownloads", memory;
function readerAllowsFontDownloads() {
  try {
    let raw = globalThis.localStorage?.getItem(FONT_DOWNLOADS_KEY);
    if (raw === "true") return !0;
    if (raw === "false") return !1;
  } catch {
  }
  return memory ?? FONT_DOWNLOADS_DEFAULT;
}
function setReaderAllowsFontDownloads(allow) {
  memory = allow;
  try {
    globalThis.localStorage?.setItem(FONT_DOWNLOADS_KEY, String(allow));
  } catch {
  }
}

// src/docx/docx-webfonts.ts
var DOCX_WEBFONT_LINK_PREFIX = "docx-editor-webfonts", OFF = { href: null, families: [], unavailable: [], timedOut: false };
function docxGoogleFontsBase(option) {
  return resolveGoogleFontsCss2Base(option, null, "docx-editor");
}
function runsOf(model) {
  try {
    return collectDocxWebfontRuns(model);
  } catch {
    return [];
  }
}
var instances = 0;
function replacesTextOnly(transactions) {
  return transactions.every(
    (transaction) => transaction.steps.every(
      (step, index) => step instanceof ReplaceStep || renamesNode(transaction, step, index)
    )
  );
}
function renamesNode(transaction, step, index) {
  if (!(step instanceof ReplaceAroundStep)) return false;
  let { from, to, gapFrom, gapTo, insert, slice } = step, before = transaction.docs[index]?.nodeAt(from), after = slice.content.firstChild;
  return !before || !after || slice.content.childCount !== 1 || slice.openStart || slice.openEnd || insert !== 1 || gapFrom !== from + 1 || gapTo !== to - 1 || to !== from + before.nodeSize || after.type !== before.type || !Mark.sameSet(after.marks, before.marks) ? false : [.../* @__PURE__ */ new Set([...Object.keys(before.attrs), ...Object.keys(after.attrs)])].every((key3) => key3 === "id" || before.attrs[key3] === after.attrs[key3]);
}
var WEBFONT_REFRESH_DELAY_MS = 400;
function whenIdle(task) {
  typeof requestIdleCallback == "function" ? requestIdleCallback(task, { timeout: 2e3 }) : setTimeout(task);
}
var DocxWebfonts = class {
  /** The host's `googleFonts` value; unset leaves the choice to the reader. */
  option;
  linkId = `${DOCX_WEBFONT_LINK_PREFIX}-${++instances}`;
  #lastKey;
  /** The faces the open document embeds, registered for as long as it is open. */
  embedded = new DocxEmbeddedFonts();
  #embeddedFor;
  #scheduled;
  /** The CSS2 base the loader uses: the host's value, else the reader's Trust Center choice. */
  base() {
    return docxGoogleFontsBase(effectiveFontDownloads(this.option, readerAllowsFontDownloads()));
  }
  /** Registers the document's embedded faces once per document (its font list is the identity). */
  async #loadEmbedded(doc, model) {
    this.#embeddedFor === model.embeddedFonts && this.#embeddedFor !== void 0 || (this.#embeddedFor = model.embeddedFonts ?? [], await this.embedded.load(doc, model));
  }
  /**
   * Point this editor's `<link>` at the faces `model` needs and wait (bounded) for them; with
   * the option off the `<link>` is removed and nothing is requested. Never rejects.
   */
  async prepare(doc, model, wait = {}) {
    if (!doc?.head) return OFF;
    await this.#loadEmbedded(doc, model);
    let base = this.base();
    if (base === null)
      return this.#lastKey = void 0, syncGoogleWebfontStylesheet(doc, this.linkId, null), OFF;
    let runs = runsOf(model);
    this.#lastKey = webfontRunsKey(base, runs);
    try {
      return await prepareWebfontsLazily(
        {
          document: doc,
          linkId: this.linkId,
          runs,
          embedded: this.embedded.families,
          base,
          ...wait
        },
        () => this.base()
      );
    } catch {
      return OFF;
    }
  }
  /**
   * Requests newly picked fonts while editing without touching the stylesheet when the document's
   * font set has not changed. Never rejects.
   */
  refreshIfChanged(doc, model) {
    if (!doc?.head) return Promise.resolve(OFF);
    let base = this.base();
    if (base === null) return Promise.resolve(OFF);
    let runs = runsOf(model), key3 = webfontRunsKey(base, runs);
    return key3 === this.#lastKey ? Promise.resolve(OFF) : (this.#lastKey = key3, prepareWebfontsLazily(
      {
        document: doc,
        linkId: this.linkId,
        runs,
        embedded: this.embedded.families,
        base
      },
      () => this.base()
    ).catch(() => OFF));
  }
  /**
   * {@link refreshIfChanged} after an edit. Collecting the runs walks the whole document, too slow
   * to repeat on every keystroke of a long one, so typed, deleted and pasted text (`immediate`
   * false) is checked once editing pauses, on an idle callback: a face new text needs is still
   * requested a moment after the pause. A picked font or style (`immediate`) is requested at once.
   * `model` is read when the check runs; `undefined` (the editor has gone) skips it.
   */
  refreshAfterEdit(doc, model, immediate) {
    if (!doc?.head) return;
    clearTimeout(this.#scheduled), this.#scheduled = void 0;
    let check = () => {
      let current2 = model();
      current2 && this.refreshIfChanged(doc, current2);
    };
    immediate ? check() : this.#scheduled = setTimeout(() => {
      this.#scheduled = void 0, whenIdle(check);
    }, WEBFONT_REFRESH_DELAY_MS);
  }
  /**
   * Start downloading the faces `bytes` declares before it is parsed (see `prefetchWebfonts`),
   * so they are usually ready when {@link prepare} waits. Never throws.
   */
  prefetch(doc, bytes) {
    doc?.head && prefetchWebfontsLazily(
      {
        document: doc,
        linkId: this.linkId,
        bytes,
        base: this.base()
      },
      () => this.base()
    );
  }
  /** Whether this editor's `<link>` (or its early `-prefetch` one) is in `doc`. */
  linked(doc) {
    return !!(doc?.getElementById(this.linkId) ?? doc?.getElementById(prefetchLinkId(this.linkId)));
  }
};
async function refreshDocxWebfonts(host) {
  let doc = host.element.ownerDocument, had = host.webfonts.linked(doc);
  await host.webfonts.prepare(doc, host.model), had && !host.webfonts.linked(doc) && host.shell.printLayout?.remeasure();
}
function fontDownloadOptions(webfonts) {
  let locked = fontDownloadLock(webfonts.option);
  return {
    allowFontDownloads: locked ?? readerAllowsFontDownloads(),
    fontDownloadsLocked: locked !== void 0
  };
}
function setFontDownloads(host, allow) {
  fontDownloadLock(host.webfonts.option) === void 0 && (setReaderAllowsFontDownloads(allow), refreshDocxWebfonts(host));
}

// src/docx/draw-loader.ts
var loaded2, loading2, drawTab = () => loaded2;
function loadDrawTab(core) {
  return loading2 ??= import('./draw-tab-NQSNX5XS.js').then(
    (module) => (module.setDrawHelpers({ locateFloat, nextFloatHeight }), loaded2 = module),
    (cause) => {
      throw loading2 = void 0, cause;
    }
  ), loading2.then((module) => (module.mountDrawPanel(core), core.refreshControls(), module));
}

// src/docx/refresh-modules.ts
function once(load) {
  let loading3;
  return () => loading3 ??= load().catch((cause) => {
    throw loading3 = void 0, cause;
  });
}
var signedDocumentModule = once(() => import('./signed-document-UVNGV5BO.js')), insertPartsModule = once(() => import('./insert-parts-ribbon-7GQALUCS.js'));

// src/docx/editor-core.ts
var EditorCore = class {
  constructor(element) {
    this.element = element;
    this.vba = new ProductVba(
      element,
      () => element.shadowRoot && this.shell.vbaNotices ? {
        product: "word",
        appName: "Microsoft Word",
        dialogs: element.shadowRoot,
        notices: this.shell.vbaNotices,
        fileName: () => this.shell.chrome?.fileName ?? this.pendingFileName ?? DEFAULT_FILE_NAME,
        locale: () => this.locale,
        readOnly: () => this.readOnly || this.collab.active,
        officeHost: async (signal, basic) => (await import('./vba-host-OSO4FNBW.js')).documentVbaHost(this, signal, basic ? "writer" : "word"),
        onChange: () => this.notifyChange(),
        onNotice: (message) => {
          alertDialog({ host: element, title: "Microsoft Word", message });
        }
      } : null
    ), this.dirtyState = new DirtyState((dirty) => emit(element, "dirty-change", dirty)), this.pageTracker = new PageTracker(element), this.collab = new CollaborationSession(element, () => this.view), this.room = roomFor(this), this.collab.onYjsChange = (session) => this.room.yjsChanged(session), this.inserts = new InsertController({
      view: () => this.targetView(),
      model: () => this.model,
      contentWidth: () => this.contentWidth(),
      paper: () => this.shell.paper,
      toolbar: () => this.shell.toolbar,
      reportError: (error) => emit(element, "document-error", error),
      refresh: () => this.refreshControls(),
      relayout: () => this.pages.relayout(),
      fileName: () => {
        let name = this.shell.chrome?.fileName;
        return name && name !== DEFAULT_FILE_NAME ? name : void 0;
      },
      newMediaPartName: (contentType) => this.collab.yjs?.media.partName(contentType) ?? newPicturePartName(contentType),
      stageMedia: (name, part) => this.collab.yjs?.media.publish(name, part),
      mediaBytes: (name) => this.collab.yjs?.media.get(name)?.bytes ?? this.inserts.media(name, this.loaded?.media)
    }), this.formatDialogs = new FormatDialogs({
      view: () => this.targetView(),
      reportError: (error) => emit(element, "document-error", error),
      reviewView: () => this.view,
      historyView: () => this.parts.usesBodyHistory() ? this.view : this.targetView(),
      model: () => this.model,
      canDefineList: () => !this.readOnly && !this.collab.active,
      theme: () => this.model.theme,
      fontFamilies: () => this.viewOptions.customization.fontFamilies,
      zoom: {
        percent: () => Math.round(this.pages.zoom * 100),
        setPercent: (percent2) => this.pages.setZoom(percent2),
        fitPercent: (mode) => this.pages.measureFit(mode) ?? 100,
        fit: (mode) => this.pages.zoomTo(mode)
      },
      pageSetup: {
        section: () => this.pages.currentSection(),
        canEdit: () => !this.readOnly && !this.collab.active,
        apply: (values) => this.pages.applyPageSetupValues(values)
      },
      lineNumbers: {
        section: () => this.pages.currentSection(),
        canEdit: () => !this.readOnly && !this.collab.active,
        apply: (settings) => this.pages.applyLineNumberSettings(settings)
      },
      watermark: {
        current: () => this.pages.currentWatermark(),
        canEdit: () => !this.readOnly && !this.collab.active,
        apply: (spec) => this.pages.applyWatermark(spec),
        stagePicture: (file) => stageWatermarkPicture(
          file,
          (contentType) => this.collab.yjs?.media.partName(contentType) ?? newPicturePartName(contentType),
          (name, part) => {
            this.inserts.pendingMedia.set(name, part), this.collab.yjs?.media.publish(name, part);
          }
        ),
        pictureSize: (partName, contentType) => watermarkPictureSize(this.inserts.media(partName, this.loaded?.media), contentType),
        textArea: () => {
          let { width, height, marginLeft, marginRight, marginTop, marginBottom } = this.model.page;
          return {
            widthPt: (width - marginLeft - marginRight) * 0.75,
            heightPt: (height - marginTop - marginBottom) * 0.75
          };
        },
        reportError: (cause) => dispatchDocumentError(element, cause)
      },
      convertNotes: {
        counts: () => ({
          footnotes: this.model.footnotes?.length ?? 0,
          endnotes: this.model.endnotes?.length ?? 0
        }),
        canEdit: () => this.host.canEditOutsideBody(),
        apply: (conversion) => this.parts.convertNotes(conversion)
      },
      pageBorders: {
        section: () => this.pages.currentSection(),
        canEdit: () => !this.readOnly && !this.collab.active,
        apply: (borders) => this.pages.applyPageBorders(borders)
      },
      columns: {
        section: () => this.pages.currentSection(),
        canEdit: () => !this.readOnly && !this.collab.active,
        apply: (columns, footnoteColumns) => this.pages.applyColumns(columns, footnoteColumns)
      },
      inspector: inspectorActions({
        view: () => this.view,
        model: () => this.model,
        canEdit: () => !this.readOnly && !this.collab.active && !locksStories(this.model.protection),
        reportError: (cause) => dispatchDocumentError(this.element, cause)
      }),
      restrictEditing: {
        protection: () => this.model.protection,
        apply: (protection) => this.applyProtection(protection),
        user: () => this.reviewAuthor,
        highlight: () => this.highlightEditableRegions,
        setHighlight: (on2) => {
          this.highlightEditableRegions = on2, this.view?.dispatch(this.view.state.tr.setMeta("docx-protection", true));
        }
      }
    }), this.imageMedia = new ImageMediaCache(
      (partName) => this.collab.yjs?.media.get(partName)?.bytes ?? this.inserts.media(partName, this.loaded?.media)
    ), this.host = {
      element,
      view: () => this.view,
      model: () => this.model,
      setModel: (model) => {
        this.model = model;
      },
      locale: () => this.locale,
      // A document protected for forms lets only its body's fields change, as in Word.
      canEditOutsideBody: () => !this.readOnly && !this.collab.active && !locksStories(this.model.protection),
      edited: () => this.markEditedOutsideBody(),
      reportError: (cause) => dispatchDocumentError(element, cause)
    }, this.parts = new PartsController({
      ...this.host,
      reviewDisplayMode: () => this.reviewDisplayMode,
      savedModel: () => this.loaded?.model,
      tracksChanges: () => this.recordsChanges(),
      forcesTracking: () => this.viewOptions.customization.forceTrackChanges,
      reviewAuthor: () => this.reviewAuthor,
      revisionIds: () => this.collab.ids,
      images: () => this.imageMedia,
      plugins: () => this.inserts.plugins(),
      sectionIndex: () => this.view ? currentSectionIndex(this.view, this.model) : 0,
      refreshControls: () => this.refreshControls(),
      keepOpenWithin: () => [
        this.shell.toolbar,
        this.shell.searchPanel?.element,
        this.inserts.linkDialog.element,
        this.inserts.pictureDialog.element,
        this.inserts.smartArt.dialog.element,
        this.inserts.smartArt.pane,
        ...this.formatDialogs.elements
      ]
    }), this.pages = new PageController({
      ...this.host,
      paper: () => this.shell.paper,
      toolbar: () => this.shell.toolbar,
      statusBar: () => this.shell.chrome?.statusBar,
      printLayout: () => this.shell.printLayout,
      printEditing: (active2) => this.shell.printEditing?.setActive(active2),
      beforeViewChange: () => {
        this.mailings?.stopPreview(), this.parts.activeView() && this.parts.closeHeaderFooter(this.shell.canvas, this.shell.paper);
      },
      configureRibbon: () => applyViewOptions(this),
      refreshEditable: () => this.view?.setProps({ editable: () => this.canEditBody() }),
      refreshControls: () => this.refreshControls(),
      reviewAuthor: () => this.reviewAuthor,
      collaborating: () => this.collab.active,
      revisionIds: () => this.collab.ids,
      forcesTracking: () => this.viewOptions.customization.forceTrackChanges
    });
  }
  element;
  vba;
  recovery;
  model = createDocument();
  /** Tabs the host added after Word's own (`ribbonAddIns` of the element). */
  ribbonAddIns = [];
  view;
  loaded;
  get requiresMacroCopy() {
    return !!this.loaded?.requiresMacroCopy || !!this.loaded?.vba?.suspicious || hasUntrustedVbaProject(this.loaded?.vba);
  }
  get requiresSignatureCopy() {
    return this.vba.removesSignature || !!this.loaded?.model.signatures;
  }
  /** Predict the format for Save As. The serialized package determines the final name. */
  get wordExtension() {
    let source = this.loaded?.packageExtension, template = source === "dotx" || source === "dotm", macros = this.vba.hasProjectChanges || !hasUntrustedVbaProject(this.loaded?.vba) && (source === "docm" || source === "dotm" || !!this.loaded?.vba?.macroEnabled);
    return wordOutputExtension(template, macros);
  }
  loadGeneration = 0;
  /**
   * Counts the documents shown: another file's, or a room's. An edited copy of the open one
   * (`replaceContent`) is the same file, and one still being read is not shown yet.
   */
  fileGeneration = 0;
  /** Counts the edits, so content read meanwhile is never shown over one (`replaceContent`). */
  revision = 0;
  loading = false;
  mailings;
  mailMergeDataSource;
  emailProvider;
  /** The host's `readOnly` switch. A collaboration `viewer` role locks the editor on top of it. */
  hostReadOnly = false;
  /** True while `applyReadOnly` writes the `read-only` attribute. */
  reflectingReadOnly = false;
  shownReadOnly = false;
  shownHostReadOnly = false;
  /**
   * Effective: the host's switch, a `viewer` role, or `capabilities.edit` off. Assigning sets
   * the host's switch only, so nothing that assigns it can lift the other two.
   */
  get readOnly() {
    return this.hostReadOnly || this.roleLocked || !this.viewOptions.customization.canEdit || this.cloudFile?.canEdit === false || this.signatureLocked;
  }
  set readOnly(value) {
    this.hostReadOnly = value;
  }
  /** Applies the effective value to the view, controls and attribute. */
  applyReadOnly() {
    this.view?.setProps({ editable: () => this.canEditBody() }), this.readOnly && this.parts.closeHeaderFooter(this.shell.canvas, this.shell.paper), this.refreshControls(), this.reflectingReadOnly = true;
    try {
      reflectAttribute(this.element, "read-only", this.hostReadOnly);
    } finally {
      this.reflectingReadOnly = false;
    }
    this.shownReadOnly = this.readOnly, this.shownHostReadOnly = this.hostReadOnly;
  }
  /** True while a collaboration `viewer` role holds the editor read-only. */
  get roleLocked() {
    return this.collab.yjs?.session.role === "viewer";
  }
  /** Applies the effective value, then reports it when it or the host's switch changed. */
  reportReadOnly(change) {
    let wasReadOnly = this.shownReadOnly, wasHost = this.shownHostReadOnly;
    change?.(), this.applyReadOnly();
    let readOnly = this.readOnly;
    readOnly === wasReadOnly && this.hostReadOnly === wasHost || emit(this.element, "readonly-change", {
      readOnly,
      locked: this.roleLocked,
      hostReadOnly: this.hostReadOnly
    });
  }
  /** Joining or leaving a room can change the role lock: apply it and report a change. */
  roleChanged() {
    this.reportReadOnly();
  }
  /** Set before mounting to render only the document surface. */
  surfaceOnly = false;
  /** Host-owned workflows for surface mode (link, find and replace, picture picker). */
  surfaceActions = {};
  /** Where File > Save and Open go instead of a download and the file picker (`storage`). */
  storage = void 0;
  wordDesignPreferences;
  onlineVideoHosts = [];
  /** The host's video search for Insert > Online Video (bring your own; none by default). */
  onlineVideoSearch = void 0;
  /** Building blocks shared by every document, kept in the host's `buildingBlocksStore`. */
  buildingBlocks = new SharedBuildingBlocks(() => this.refreshControls());
  /** The host's signing key for Sign (bring your own: a certificate and a sign function). */
  documentSigner = void 0;
  /**
   * A document whose signatures verify opens read-only, as Word opens a signed document; Edit
   * Anyway lifts it after warning that editing removes the signatures.
   */
  signatureLocked = false;
  /** The tracking settings of the document as opened, which `forceTrackChanges.restoreOnSave` saves. */
  trackingAtOpen = {};
  pendingWordDesign;
  /** Cloud places File > Open offers next to this device (`fileProviders`). */
  fileProviders = [];
  /**
   * The file opened from a cloud place: its storage replaces `storage` for this document and
   * `canEdit: false` locks the editor on top of the host's switch. Any other load clears it.
   */
  cloudFile = void 0;
  /** Ends the cloud file (a new document loaded), lifting the lock it held. */
  endCloudFile() {
    this.cloudFile && (this.cloudFile = void 0, this.reportReadOnly());
  }
  locale = "en";
  reviewAuthor = "Author";
  theme = "auto";
  themeColors;
  appliedThemeVars = [];
  reviewDisplayMode = "all";
  /** Review > Show Markup: whether formatting is marked and whose changes are. */
  reviewMarkup = DEFAULT_REVIEW_MARKUP;
  detachedState;
  pendingFileName;
  shell = {};
  collab;
  /** The declarative `collaboration` property and the Yjs state reporting. */
  room;
  inserts;
  formatDialogs;
  imageMedia;
  host;
  parts;
  pages;
  viewOptions = new ViewOptions();
  /** This editor's Read Aloud playback; the browser's one voice is shared with other editors. */
  readAloud = new ReadAloudSession(this);
  /** The `googleFonts` option and this editor's webfont `<link>`. */
  webfonts = new DocxWebfonts();
  /** The host's `fonts` option, and the faces it registered in this editor's document. */
  fontsOption;
  hostFonts = createHostFonts(() => this.element.ownerDocument.fonts);
  dirtyState;
  pageTracker;
  wordText = "";
  /**
   * Whether edits are recorded as tracked changes: the document's setting, tracked-changes
   * protection or `customization.forceTrackChanges`. The last holds whatever the document or a
   * collaboration room says, so a peer turning the room's setting off does not stop this editor.
   */
  recordsChanges() {
    return !!this.model.trackChanges || forcesTrackChanges(this.model.protection) || this.viewOptions.customization.forceTrackChanges;
  }
  /** File > Options > Display, Update fields before printing: run before printing and PDF export. */
  async updateFieldsBeforePrint() {
    let view = this.view;
    this.viewOptions.updateFieldsBeforePrint && view?.editable && !this.readOnly && await this.inserts.updateFields(view);
  }
  contentWidth() {
    return this.model.page.width - this.model.page.marginLeft - this.model.page.marginRight;
  }
  setReviewDisplay(value) {
    let mode = normalizeReviewDisplay(value), changed = mode !== this.reviewDisplayMode;
    this.reviewDisplayMode = mode, reflectAttribute(this.element, "review-display", mode), changed && (this.view && this.view.dispatch(this.view.state.tr.setMeta("addToHistory", false)), this.parts.refreshReviewDisplay(), this.pages.relayout());
  }
  /** Toggles a Show Markup item (`formatting`, `all-reviewers` or `author:<name>`). */
  setReviewMarkup(value) {
    this.reviewMarkup = toggleReviewMarkup(
      this.reviewMarkup,
      value,
      this.view ? reviewersOf(this.view) : []
    ), this.view && this.view.dispatch(this.view.state.tr.setMeta("addToHistory", false)), this.pages.relayout(), this.refreshControls();
  }
  /** The chart painter loaded after a chart was drawn as its frame: draw the charts again. */
  repaintCharts() {
    this.view?.setProps({ nodeViews: bodyImageNodeViews(this) }), this.pages.relayout();
  }
  /** Review > Restrict Editing > Highlight the regions I can edit. */
  highlightEditableRegions = true;
  /** Each body field is one unit whose result cannot be edited (`atomicFields`). */
  atomicFields = false;
  /** Run formatting may change inside content-locked controls (`contentLockAllowsFormatting`). */
  contentLockAllowsFormatting = false;
  /** Print Layout shades the controls the reader can type in (`highlightEditableControls`). */
  highlightEditableControls = false;
  /** Print Layout shades fields: never, those the selection touches, or all (`fieldShading`). */
  fieldShading = "never";
  /** Classes Print Layout draws over a host's targets (`decorations`). */
  decorations = [];
  /** Starts or stops Review > Restrict Editing; saving writes it to settings.xml. */
  applyProtection(protection) {
    let { protection: _previous, ...rest } = this.model;
    this.model = protection ? { ...rest, protection } : rest, locksStories(protection) && this.parts.activeView() && this.parts.closeHeaderFooter(this.shell.canvas, this.shell.paper), this.view?.dispatch(this.view.state.tr.setMeta("docx-protection", true)), this.markEditedOutsideBody(), this.refreshControls();
  }
  canEditBody() {
    return this.pages?.viewMode !== "read" && !this.readOnly && (!this.collab.yjs || this.collab.yjs.session.canWrite());
  }
  /** The ribbon acts on an open header/footer/note editor, otherwise on the main text. */
  targetView() {
    return this.parts.activeView() ?? this.view;
  }
  notifyChange() {
    this.revision++, this.dirtyState.set(true), emit(this.element, "document-change", this.model);
  }
  markEditedOutsideBody() {
    this.shell.chrome?.setSaveState("dirty"), this.pages.relayout(), this.notifyChange();
  }
  scheduleCollaborationSend() {
    this.collab.scheduleSend(() => this.pendingCollaboration());
  }
  pendingCollaboration() {
    let state = this.view?.state ?? this.detachedState;
    return state && this.collab.client ? this.collab.client.createPendingBatch(state) : null;
  }
  applyTransaction(transaction, remote = false) {
    let view = this.view;
    if (!view || view.isDestroyed) return;
    if (remote ||= !!(this.collab.yjs && isWordYjsRemoteTransaction(transaction)), this.collab.yjs && this.readOnly && transaction.docChanged && !remote) {
      view.updateState(view.state);
      return;
    }
    remote && transaction.setMeta(REMOTE_TRANSACTION_META, true);
    let previousDoc = view.state.doc, previousParts = view.state.doc.attrs.sectionParts, previousNotes = view.state.doc.attrs.noteParts, previousComments = view.state.doc.attrs.commentThreads, result = view.state.applyTransaction(transaction), applied = result.state, docChanged = !applied.doc.eq(view.state.doc);
    if (remote ||= !!(this.collab.yjs && !transaction.docChanged && result.transactions.some(isWordYjsRemoteTransaction)), applied === view.state) {
      view.updateState(applied);
      return;
    }
    let repaired = remote || !docChanged ? null : this.collab.active ? repairCollaborativeDocumentIds(
      applied,
      this.collab.client?.clientId ?? String(this.collab.yjs.session.clientId),
      this.collab.ids
    ) : assignMissingParagraphIds(applied, result.transactions), next = repaired ? applied.apply(repaired) : applied, incomingModel = modelForAcceptedEdit(transaction);
    incomingModel && (this.model = incomingModel);
    let stylesChanged = previousDoc.attrs.styleCatalogs !== next.doc.attrs.styleCatalogs;
    stylesChanged && (this.model = withStyleCatalogs(this.model, next.doc));
    let themeChanged = previousDoc.attrs.documentTheme !== next.doc.attrs.documentTheme;
    if (themeChanged) {
      let { theme: _old, ...rest } = this.model, theme = next.doc.attrs.documentTheme;
      this.model = theme ? { ...rest, theme } : rest;
    }
    view.updateState(next), themeChanged && view.setProps({ nodeViews: bodyImageNodeViews(this) }), docChanged && (this.readAloud.documentEdited(), this.model = docToModel(view.state.doc, this.model, previousDoc), this.webfonts.refreshAfterEdit(
      this.element.ownerDocument,
      () => this.element.isConnected ? this.model : void 0,
      stylesChanged || themeChanged || !replacesTextOnly(result.transactions)
    ), previousComments !== view.state.doc.attrs.commentThreads && this.shell.review?.commentsPanel.refresh(), this.pages.refreshPageStyles(), this.pages.relayout(), (stylesChanged || themeChanged) && this.parts.refreshReviewDisplay(), transaction.getMeta(WORD_DESIGN_DEFAULT) || (this.shell.chrome?.setSaveState("dirty"), this.notifyChange()), (previousParts !== view.state.doc.attrs.sectionParts || previousNotes !== view.state.doc.attrs.noteParts) && !transaction.getMeta(HEADER_FOOTER_INPUT) && this.parts.render(this.shell.canvas, this.shell.paper, true)), this.refreshControls(), (docChanged || remote) && this.scheduleCollaborationSend(), (docChanged || transaction.selectionSet || remote) && this.collab.presence?.schedule(), (docChanged || transaction.selectionSet) && this.reportSelection();
  }
  reportedSelection = "";
  /** `selection-change` when the body selection's automation positions or text changed. */
  reportSelection() {
    let range = selectionRangeOf(this), key3 = JSON.stringify(range);
    key3 !== this.reportedSelection && (this.reportedSelection = key3, emit(this.element, "selection-change", range));
  }
  reportedMode = "";
  /**
   * `mode-change` when the editing mode or the document view changed. The first state is only
   * recorded once a document is shown: the event reports changes, not the editor's start.
   */
  reportMode() {
    if (!this.view) return;
    let detail2 = {
      mode: this.readOnly ? "view" : "edit",
      view: this.pages.views.active
    }, key3 = `${detail2.mode}:${detail2.view}`;
    if (key3 === this.reportedMode) return;
    let first = !this.reportedMode;
    this.reportedMode = key3, first || emit(this.element, "mode-change", detail2);
  }
  refreshControls() {
    this.mailings?.state.preview && !this.host.canEditOutsideBody() && this.mailings.stopPreview(), this.reportMode(), this.element.dispatchEvent(new CustomEvent("editor-state-change")), this.parts.syncSection(this.shell.canvas, this.shell.paper), this.shell.headings?.sync(this.locale), this.shell.toolbar && findLocalizedControl(this.shell.toolbar, "Navigation pane")?.setAttribute(
      "aria-pressed",
      String(this.shell.headings?.isOpen ?? false)
    );
    let { searchPanel, printLayout, review, chrome, toolbar } = this.shell, reviewDisplay = toolbar?.querySelector(
      "[data-review-display-control]"
    );
    reviewDisplay && (reviewDisplay.value = this.reviewDisplayMode), toolbar && this.view && syncShowMarkupMenu(toolbar, reviewersOf(this.view), this.reviewMarkup), searchPanel?.refresh(), (this.signatureLocked || this.model.signatures) && signedDocumentModule().then((m) => m.syncSignedDocumentBar(this, confirmDialog)), this.shell.chartFormat?.refresh(), review?.commentsOpen && review.commentsPanel.refresh(), this.pages.viewMode === "print" && (printLayout?.refreshCurrentPage(false), this.shell.printEditing?.refresh(), this.shell.printFloats?.refresh());
    let status = refreshEditorControls(
      toolbar,
      this.targetView(),
      this.model,
      !this.canEditBody(),
      this.collab.active,
      this.locale,
      this.element.lang,
      this.pages.viewMode === "print" ? printLayout?.pageStatus() : null,
      !!review?.commentsOpen,
      this.canEditBody() && (!this.collab.active || !!this.collab.yjs?.sharedComments),
      this.targetView() === this.view && this.canEditBody() && !this.collab.active && !this.model.protection?.enforced && !this.viewOptions.customization.forceTrackChanges,
      this.pages.viewMode === "print",
      { policy: this.viewOptions.customization.revisions, author: this.reviewAuthor }
    );
    toolbar && syncDesignControls(this, toolbar), toolbar && (this.model.glossary?.length || this.buildingBlocks.entries().length || this.onlineVideoHosts.length || toolbar.querySelector("[data-insert-parts]")) && insertPartsModule().then(
      (m) => m.syncInsertParts(
        toolbar,
        this.model.glossary,
        this.onlineVideoHosts,
        this.buildingBlocks.entries(),
        !!this.documentSigner && !this.collab.active
      )
    ), drawTab()?.syncDraw(this), syncMailingsRibbon(this), syncReferencesRibbon(this), syncTableTab(this), toolbar && syncForcedTrackingControls(toolbar, this.viewOptions.customization.forceTrackChanges), this.inserts.smartArt.sync(), this.inserts.equations.sync();
    let target = this.targetView();
    toolbar && target && syncSmartArtDesign(
      toolbar,
      target.state,
      target.editable && this.canEditBody(),
      this.inserts.smartArt.textPaneOpen
    ), status && (this.wordText = status.wordText, chrome?.refresh(status.pageText, status.wordText)), this.pages.syncControls(), this.pages.views.sync(), toolbar && syncHeaderFooterRibbon(
      toolbar,
      this.parts.headerFooterContext(),
      this.model,
      this.host.canEditOutsideBody()
    ), syncPageState(this), chrome?.ribbonActions.setCommentsOpen(!!review?.commentsOpen), toolbar && review?.syncCommentControls(toolbar);
  }
  /** Scrolling only changes page state, never formatting controls or document statistics. */
  refreshPageStatus() {
    let { printLayout, printEditing, chrome } = this.shell;
    printLayout?.refreshCurrentPage(), printEditing?.refresh();
    let status = printLayout?.pageStatus();
    status && chrome?.statusBar.setPageAndWords(
      formatPageStatus(this.locale, status.current, status.total),
      this.wordText
    ), syncPageState(this), this.surfaceOnly && this.element.dispatchEvent(new CustomEvent("editor-state-change"));
  }
};

// src/bindings/collaboration/marks.ts
var SHARED = /* @__PURE__ */ Symbol.for("ooxml-ui.shared-collaboration");

// raw-css:src/docx/styles/aliases.css?raw
var aliases_default = `/* Resolve legacy overrides at the editor boundary; canonical Office tokens otherwise inherit. */
:host {
	--word: var(--dve-primary, var(--office-accent, #2563eb));
	--word-strong: color-mix(in srgb, var(--dve-primary, var(--office-accent, #2563eb)) 70%, #000);
	--word-soft: color-mix(
		in srgb,
		var(--dve-primary, var(--office-accent, #2563eb)) 12%,
		transparent
	);
	--blue: var(--word);
	--accent-soft: var(--dve-accent, var(--office-selected, #e5e7eb));
	--ink: var(--dve-foreground, var(--office-foreground, #1f2937));
	--muted: var(--dve-muted-foreground, var(--office-muted-foreground, #6b7280));
	--line: var(--dve-border, var(--office-border, #d1d5db));
	/* Form control boundaries (combo boxes, fields): 3:1 against the chrome. */
	--control-line: var(--_dve-input);
	--canvas: var(--dve-muted, var(--office-surface, #f3f4f6));
	--surface: var(--dve-card, var(--office-surface, #f3f4f6));
	--chrome: var(--dve-background, var(--office-background, #fff));
}
`;

// raw-css:src/docx/styles/base.css?raw
var base_default = `:host {
	display: block;
	box-sizing: border-box;
	width: 100%;
	height: 100%;
	min-height: 0;
	color: var(--ink);
	font: var(--office-font-size, 13px) / var(--office-line-height, 1.4)
		var(--office-font, system-ui, sans-serif);
}
.dve-frame {
	display: flex;
	box-sizing: border-box;
	width: 100%;
	height: 100%;
	min-height: 0;
	min-width: 0;
	flex-direction: column;
	overflow: hidden;
	border: 1px solid var(--line);
	background: var(--surface);
	box-shadow: 0 2px 8px #20212420;
}
/* Keyboard focus ring for every interactive part of the chrome. */
:focus-visible {
	outline: 2px solid var(--dve-ring, var(--office-ring, #2563eb));
	outline-offset: 1px;
}
.dve-paper .ProseMirror:focus-visible {
	outline: none;
}
/* Only the chrome follows the theme; document pages stay white like Word's. */
.dve-paper,
.dve-print-page {
	color-scheme: light;
}
`;

// raw-css:src/docx/styles/ribbon.css?raw
var ribbon_default = `.dve-ribbon {
	display: flex;
	flex: none;
	min-width: 0;
	flex-direction: column;
	background: var(--surface);
	border-bottom: 1px solid var(--line);
}
/* The tab row is drawn by the shared office-ui-ribbon; these colour and size it. */
.dve-ribbon {
	--office-ribbon-tab-height: 39px;
	/* Contextual tab labels stay legible on a dark ribbon. */
	--office-ribbon-contextual: light-dark(#0f7b6c, #5fd4c4);
	--office-tab-indicator-width: 3px;
}
/* Word's File tab is text, not a filled button. */
.dve-ribbon::part(file) {
	background: none;
	color: var(--word);
	font-weight: 600;
}
.dve-ribbon::part(file):hover {
	background: var(--word-soft);
}
.dve-ribbon::part(head) {
	padding: 0 14px;
}
.ribbon-panel {
	flex: none;
	box-sizing: border-box;
	min-width: 0;
	/* One height for every tab, as in Word, so switching tabs never moves the document. */
	height: 104px;
	display: flex;
	flex-wrap: nowrap;
	align-items: stretch;
	gap: 4px;
	padding: 6px 10px 4px;
	overflow-x: auto;
	overflow-y: hidden;
	overscroll-behavior-x: contain;
	scrollbar-width: thin;
}
.ribbon-panel[hidden] {
	display: none;
}
.ribbon-group {
	display: flex;
	flex: 0 0 auto;
	flex-wrap: wrap;
	align-content: flex-start;
	align-items: center;
	min-width: 0;
	max-width: 330px;
	gap: 4px 2px;
	padding: 2px 10px 18px 2px;
	border-right: 1px solid var(--line);
}
.ribbon-row {
	min-width: 0;
	display: flex;
	flex: 0 0 100%;
	flex-wrap: nowrap;
	align-items: center;
	gap: 2px;
}
.ribbon-group:last-child {
	border: 0;
}
.ribbon-group::after {
	position: absolute;
	right: 0;
	bottom: 2px;
	left: 0;
	color: var(--muted);
	font-size: 10px;
	line-height: 1.1;
	text-align: center;
	content: attr(data-caption);
}
.ribbon-panel[data-panel='Home'] .ribbon-group[data-label='Clipboard'] {
	width: auto;
	max-width: none;
	flex-wrap: nowrap;
}
/* Paste's width; the folded group's button sizes to its caption, which is longer in some locales. */
.ribbon-panel[data-panel='Home']
	.ribbon-group[data-label='Clipboard']
	button.ribbon-large:not(.ribbon-overflow-button) {
	width: 56px;
}
.ribbon-panel[data-panel='Home'] .ribbon-group[data-label='Font'] {
	width: 338px;
}
.ribbon-panel[data-panel='Home'] .ribbon-group[data-label='Paragraph'] {
	/* The list-level and indent commands need room before the Sort and paragraph-mark buttons. */
	width: 310px;
	max-width: none;
}
.ribbon-group[data-label='Paragraph'] .ribbon-small {
	width: 24px;
	min-width: 24px;
}
.ribbon-group[data-label='Paragraph'] .ribbon-menu-compact {
	width: 36px;
	flex: none;
}
.ribbon-panel[data-panel='Home'] .ribbon-group[data-label='Styles'] select {
	width: 100%;
	max-width: 100%;
}
.dve-ribbon[data-editor-locale='de']
	.ribbon-panel[data-panel='Home']
	.ribbon-group[data-label='Font'] {
	width: 362px;
	max-width: none;
}
.dve-ribbon[data-editor-locale='fr']
	.ribbon-panel[data-panel='Home']
	.ribbon-group[data-label='Editing'],
.dve-ribbon[data-editor-locale='de']
	.ribbon-panel[data-panel='Home']
	.ribbon-group[data-label='Editing'] {
	width: 176px;
}
.ribbon-group[data-label='Language'] {
	flex: 0 0 100%;
}
.ribbon-panel[data-panel='Review'] .ribbon-group[data-label='Tracking'],
.ribbon-panel[data-panel='Review'] .ribbon-group[data-label='Changes'],
.ribbon-panel[data-panel='Review'] .ribbon-group[data-label='Comments'] {
	flex: 0 0 auto;
}
.ribbon-group button {
	min-width: 32px;
	flex: none;
	height: 31px;
	border: 1px solid transparent;
	border-radius: var(--dve-radius, var(--office-radius, 4px));
	background: transparent;
	color: var(--ink);
	font: 500 14px var(--office-font, system-ui, sans-serif);
	cursor: pointer;
	padding: 0 4px;
	/* A label wider than its slot ends in an ellipsis (the title tooltip has the full text). */
	max-width: 100%;
	overflow: hidden;
	text-overflow: ellipsis;
	white-space: nowrap;
}
.ribbon-row > button,
.ribbon-row > select {
	flex: 0 1 auto;
	min-width: 0;
}
.ribbon-row > button {
	min-width: 32px;
}
.ribbon-group button:hover:not(:disabled) {
	background: var(--accent-soft);
	border-color: var(--line);
}
.ribbon-group button[aria-pressed='true'] {
	background: var(--accent-soft);
	color: var(--blue);
}
.ribbon-group .tool-bold {
	font-weight: 800;
}
.ribbon-group .tool-italic {
	font-style: italic;
}
.ribbon-group .tool-underline {
	text-decoration: underline;
}
.ribbon-group select {
	flex: none;
	max-width: 150px;
	height: 30px;
	border: 1px solid var(--line);
	border-radius: 3px;
	background: var(--surface);
	padding: 0 7px;
	color: var(--ink);
	font: 12px var(--office-font, system-ui, sans-serif);
	/* Long localized labels end in an ellipsis; the full text is the title tooltip. */
	overflow: hidden;
	text-overflow: ellipsis;
	white-space: nowrap;
}
.ribbon-group select option {
	background: var(--surface);
	color: var(--ink);
}
.ribbon-group select.font-family-select {
	width: 120px;
}
.ribbon-group select.font-size-select {
	width: 52px;
}
.ribbon-group[data-label='Font'] .ribbon-row button {
	min-width: 28px;
	padding-inline: 0;
}
/* Split-button carets keep their 24px target (ribbon-buttons.css), not the row minimum. */
.ribbon-group[data-label='Font'] .ribbon-row .ribbon-split .ribbon-caret {
	min-width: 24px;
}
.ribbon-group select.spacing-select {
	width: 150px;
}
.ribbon-group select.line-spacing-select {
	width: 112px;
}
.dve-body {
	display: flex;
	flex: 1;
	min-height: 0;
	min-width: 0;
}
.dve-canvas {
	flex: 1;
	min-height: 0;
	min-width: 0;
	max-height: none;
	overflow: auto;
	padding: 30px clamp(16px, 5vw, 70px) 60px;
	background: var(--canvas);
	overscroll-behavior: contain;
}

/* Forced colours: selected, current and pressed states keep a system highlight. */
@media (forced-colors: active) {
	.ribbon-group button[aria-pressed='true'] {
		forced-color-adjust: none;
		border-color: Highlight;
		background: Highlight;
		color: HighlightText;
	}
}
`;

// raw-css:src/docx/styles/ribbon-buttons.css?raw
var ribbon_buttons_default = `/* Word-style icon commands: small icon buttons, large stacked buttons and split colour buttons. */
.ribbon-group[data-label='Graphics Styles'][hidden] {
	display: none;
}
.ribbon-group[data-label='Picture Styles'] .ribbon-split button.ribbon-color {
	width: auto;
	gap: 4px;
	padding-inline: 6px 2px;
}
.ribbon-group[data-label='Picture Styles'] .ribbon-color::after {
	width: 16px;
}
.ribbon-stack[data-picture-format] .ribbon-spinner {
	width: auto;
}
.ribbon-group button.ribbon-small {
	display: inline-flex;
	align-items: center;
	justify-content: center;
	width: 28px;
	min-width: 28px;
	height: 28px;
	padding: 0;
}
.ribbon-group button.ribbon-large {
	display: flex;
	flex-direction: column;
	align-items: center;
	justify-content: flex-start;
	gap: 3px;
	width: 62px;
	height: 66px;
	padding: 4px 2px;
	font-size: 11px;
	line-height: 1.15;
	white-space: normal;
	text-align: center;
}
.ribbon-large > span {
	max-width: 100%;
	overflow: hidden;
	text-overflow: ellipsis;
}
/* Word breaks a large caption only at its spaces: never after the hyphen of "Add-ins". */
.ribbon-caption-word {
	white-space: nowrap;
}
.ribbon-stack {
	display: flex;
	flex-direction: column;
	gap: 2px;
}
.ribbon-split {
	display: inline-flex;
	align-items: center;
}
.ribbon-group .ribbon-split button.ribbon-color {
	position: relative;
	width: 28px;
	min-width: 28px;
	border-radius: 4px 0 0 4px;
}
.ribbon-color::after {
	position: absolute;
	right: 6px;
	bottom: 3px;
	left: 6px;
	height: 3px;
	background: var(--bar, transparent);
	outline: 1px solid var(--line);
	content: '';
}
/* WCAG 2.5.8: the caret is a 24px target. Its face stays 14px wide, as in Word; the 10px after
   it is a clear right border no state paints, so the hit area grows without the button looking
   any different. */
.ribbon-group .ribbon-split .ribbon-caret {
	display: inline-flex;
	align-items: center;
	justify-content: center;
	width: 24px;
	min-width: 24px;
	height: 28px;
	padding: 0;
	border-right: 10px solid transparent;
	border-radius: 0 4px 4px 0;
	background-clip: padding-box;
}
.ribbon-group .ribbon-split .ribbon-caret:is(:hover, [aria-expanded='true']) {
	border-right-color: transparent;
	background-clip: padding-box;
	box-shadow: inset -1px 0 var(--line);
}
.ribbon-popover {
	position: fixed;
	z-index: 1000;
	display: grid;
	grid-template-columns: repeat(6, 22px);
	gap: 4px;
	padding: 8px;
	border: 1px solid var(--line);
	border-radius: 6px;
	background: var(--surface);
	box-shadow: 0 6px 20px rgb(0 0 0 / 0.18);
}
/* In the top layer (ribbon/top-layer.ts) the UA's popover rules would centre and restyle it;
   :where keeps this no stronger than the base rule so the variants below still win. */
.ribbon-popover:where([popover]) {
	inset: auto;
	margin: 0;
	overflow: visible;
	color: inherit;
}
.ribbon-popover .swatch {
	width: 22px;
	height: 22px;
	padding: 0;
	border: 1px solid var(--line);
	border-radius: 3px;
	background: var(--swatch);
	cursor: pointer;
}
.ribbon-popover .swatch:hover,
.ribbon-popover .swatch:focus-visible {
	outline: 2px solid var(--blue);
	outline-offset: 1px;
}
.ribbon-popover .swatch-none {
	background: linear-gradient(135deg, transparent 46%, #c00000 46% 54%, transparent 54%);
}
.ribbon-group button.ribbon-inline {
	display: inline-flex;
	align-items: center;
	gap: 6px;
	height: 28px;
	padding: 0 8px 0 6px;
	font-size: 12px;
}
.ribbon-group button.ribbon-large {
	min-height: 66px;
	overflow: hidden;
}
.ribbon-group:has(.ribbon-large) {
	max-width: none;
	flex-wrap: wrap;
}
/* A row of stacked dropdown commands (Layout > Page Setup) stays on one line at the panel height. */
.ribbon-group:has(> .ribbon-menu:not(.ribbon-menu-compact)) {
	max-width: none;
	flex-wrap: nowrap;
}
.ribbon-group button.ribbon-inline {
	font-weight: 400;
}
.ribbon-group button.ribbon-large {
	width: 70px;
}
/* Insert's large buttons are narrow, but never narrower than their longest caption word: a fixed
   width clips "Bookmark" and "Comment" in wider fonts (Linux's DejaVu Sans), and in longer locales. */
.ribbon-panel[data-panel='Insert'] .ribbon-group button.ribbon-large:not(.ribbon-overflow-button) {
	width: min-content;
	min-width: 56px;
}
.ribbon-panel[data-panel='Insert'] .ribbon-group[data-label='Comments']:not([data-collapsed]) {
	min-width: 80px;
}
.ribbon-group:is([data-label='Illustrations'], [data-label='Text']) .ribbon-stack {
	align-items: stretch;
}
.ribbon-group:is([data-label='Illustrations'], [data-label='Text'])
	.ribbon-stack
	> button.ribbon-inline {
	height: 24px;
}
.ribbon-panel[data-panel='Table'] .ribbon-group button.ribbon-large {
	width: 80px;
}

.ribbon-group.dve-table-ribbon-group {
	position: relative;
	flex-wrap: nowrap;
	align-items: flex-start;
	max-width: none;
	column-gap: 6px;
}
.dve-table-ribbon-group::after {
	content: none;
}
/* Draw Table and Eraser take their caption's width, which wraps only between words. */
.dve-table-ribbon-group button.ribbon-large:not(.ribbon-overflow-button) {
	width: min-content;
	min-width: 56px;
}
.dve-table-group-caption {
	position: absolute;
	inset: auto 2px 2px;
	color: var(--muted);
	font-size: 10px;
	line-height: 1.1;
	text-align: center;
	white-space: nowrap;
}
.ribbon-group .dve-table-inline-menu {
	flex-direction: row;
	width: auto;
	height: 22px;
	justify-content: flex-start;
	padding: 0 4px;
	white-space: nowrap;
}
.dve-table-inline-menu > .ribbon-icon:first-child {
	width: 16px;
	height: 16px;
}
.ribbon-group .dve-table-inline-menu > .ribbon-icon:last-of-type {
	margin: 0 0 0 auto;
}
.ribbon-group.dve-table-ribbon-group button[data-table-command='align'] {
	height: 22px;
	padding: 1px 0;
}
/* Icon-only commands in a column (Insert Cells, Distribute Rows) keep the captioned rows' height. */
.dve-table-ribbon-group .ribbon-stack button:is(.ribbon-inline, .ribbon-small) {
	height: 22px;
}
/* Cell Size's boxes take their caption's width, so the box never covers the next commands. */
.dve-table-ribbon-group .ribbon-spinner {
	width: auto;
}
.dve-table-ribbon-group .ribbon-spinner input {
	flex: none;
}
.dve-table-ribbon-group button[data-vertical='top'] {
	align-items: flex-start;
}
.dve-table-ribbon-group button[data-vertical='bottom'] {
	align-items: flex-end;
}

/* Word-style dropdown command: the native select is transparent and covers the whole control. */
.ribbon-menu {
	box-sizing: border-box;
	position: relative;
	display: flex;
	flex-direction: column;
	align-items: center;
	gap: 3px;
	width: 70px;
	height: 66px;
	padding: 4px 2px;
	border: 1px solid transparent;
	border-radius: var(--dve-radius, var(--office-radius, 4px));
	color: var(--ink);
	font-size: 11px;
	line-height: 1.15;
	text-align: center;
}
.ribbon-menu:hover {
	border-color: var(--line);
	background: var(--accent-soft);
}
.ribbon-menu:focus-within {
	outline: 2px solid var(--blue);
	outline-offset: -1px;
}
/* Each Arrange stack fits three 24px targets above the group caption. */
.ribbon-menu-inline {
	flex-direction: row;
	justify-content: flex-start;
	width: auto;
	height: 24px;
	padding: 0 5px;
	gap: 5px;
	white-space: nowrap;
}
.ribbon-menu > span {
	max-width: 100%;
}
.ribbon-menu > .ribbon-icon:last-of-type {
	margin-top: -2px;
}
.ribbon-menu-compact {
	flex-direction: row;
	width: 44px;
	height: 28px;
	padding: 0 4px;
	justify-content: center;
	gap: 2px;
}
.ribbon-menu:is(.ribbon-menu-compact, .ribbon-menu-inline) > .ribbon-icon:last-of-type {
	margin-top: 0;
}
.ribbon-group .ribbon-menu select.ribbon-menu-input {
	position: absolute;
	inset: 0;
	width: 100%;
	max-width: none;
	height: 100%;
	opacity: 0;
	cursor: pointer;
	border: 0;
}
.ribbon-menu[data-dve-hidden] {
	display: none;
}
.ribbon-position {
	width: 84px;
}
.ribbon-stack .ribbon-small,
.ribbon-group .ribbon-stack button.ribbon-inline {
	height: 22px;
}
.ribbon-group[data-label='Arrange']:not([data-collapsed]) {
	max-width: none;
	flex-wrap: nowrap;
	align-items: flex-start;
}
.ribbon-group[data-label='Arrange'] .ribbon-stack {
	gap: 0;
}
.ribbon-group[data-label='Arrange'] .ribbon-stack button.ribbon-inline {
	height: 24px;
}
.ribbon-stack .ribbon-inline {
	justify-content: flex-start;
}
.ribbon-panel[data-panel='Header & Footer'] .ribbon-stack button.ribbon-inline {
	height: 22px;
}
.ribbon-panel[data-panel='Header & Footer'] button.ribbon-large {
	width: 112px;
}
.ribbon-panel[data-panel='Home'] .ribbon-group[data-label='Editing'] {
	width: auto;
	min-width: 110px;
}
.dve-painting,
.dve-painting * {
	cursor: copy;
}
/* The Equation tab's captions take two lines on word boundaries instead of clipping. */
.ribbon-panel.dve-equation-panel .ribbon-group button.ribbon-large {
	width: auto;
	min-width: 56px;
	max-width: 104px;
	overflow: visible;
}
.ribbon-panel.dve-equation-panel .ribbon-large > span {
	overflow: visible;
	text-overflow: clip;
	overflow-wrap: normal;
}
/* Insert > Equation's arrow, under its button. */
.ribbon-group .ribbon-command-split-large button.dve-equation-caret {
	width: 100%;
	min-width: 0;
	height: 18px;
}
`;

// raw-css:src/docx/styles/ribbon-gallery.css?raw
var ribbon_gallery_default = `/* Styles gallery: a scrolling strip of tiles with a preview of each style. */
.ribbon-gallery {
	display: flex;
	gap: 3px;
	width: 216px;
	height: 66px;
	padding: 2px;
	overflow-x: auto;
	overflow-y: hidden;
	scroll-snap-type: x proximity;
	scrollbar-width: none;
	border: 1px solid var(--line);
	border-radius: var(--dve-radius, var(--office-radius, 4px));
	background: var(--surface);
}
.ribbon-group .ribbon-gallery .style-tile {
	flex: 0 0 78px;
	display: flex;
	flex-direction: column;
	align-items: center;
	justify-content: space-between;
	height: 58px;
	min-width: 0;
	padding: 3px 2px;
	border: 1px solid transparent;
	scroll-snap-align: start;
}
.style-sample::before {
	content: attr(data-sample);
}
.style-sample {
	max-width: 100%;
	overflow: hidden;
	line-height: 1.1;
	white-space: nowrap;
}
.style-name {
	max-width: 100%;
	overflow: hidden;
	color: var(--muted);
	font-size: 10px;
	text-overflow: ellipsis;
}
.ribbon-group .ribbon-gallery .style-tile[aria-pressed='true'] {
	border-color: var(--blue);
}
.ribbon-panel[data-panel='Home'] .ribbon-group[data-label='Styles'] {
	width: 240px;
	max-width: none;
	flex-wrap: nowrap;
}
.ribbon-panel[data-panel='Home'] .ribbon-group[data-label='Styles']:not([data-collapsed]) {
	flex: 1 0 240px;
	min-width: 240px;
}
.ribbon-panel[data-panel='Home'] .ribbon-group[data-label='Styles'] .ribbon-gallery {
	flex: 1;
	min-width: 0;
	width: auto;
}
.ribbon-panel[data-panel='Home'] .ribbon-group[data-label='Styles'] .ribbon-stack {
	gap: 2px;
}

.ribbon-group[data-label='Section breaks'] {
	width: 210px;
}
.ribbon-group[data-label='Page numbers'] {
	width: 400px;
}

/* Language: labelled controls flow in short columns instead of one tall stack. A grid, not a
   wrapping flex column: Safari and Firefox size a column-wrap flex container as one column wide,
   which clipped every column after the first there. The direction pickers and the note share a
   column; each labelled language field takes a column of its own. */
.ribbon-group[data-label='Language'] {
	flex: 0 0 auto;
	align-content: flex-start;
	max-height: 86px;
	max-width: none;
	column-gap: 12px;
	overflow: hidden;
}
.ribbon-group[data-label='Language']:not([data-collapsed]) {
	display: grid;
	grid-auto-flow: column;
	grid-template-rows: auto auto;
	grid-auto-columns: max-content;
	justify-content: start;
}
.ribbon-group[data-label='Language']:not([data-collapsed]) > .multilingual-language-control {
	grid-row: span 2;
}

/* Forced colours: selected, current and pressed states keep a system highlight. */
@media (forced-colors: active) {
	.ribbon-group .ribbon-gallery .style-tile[aria-pressed='true'] {
		forced-color-adjust: none;
		border-color: Highlight;
		background: Highlight;
		color: HighlightText;
	}
}
.ribbon-popover.dve-table-style-gallery {
	grid-template-columns: minmax(0, 1fr);
	gap: 4px;
	box-sizing: border-box;
	width: min(420px, calc(100vw - 16px));
	max-height: 60vh;
	overflow: auto;
}
.dve-table-style-list {
	display: grid;
	gap: 8px;
}
.dve-table-style-family {
	display: grid;
	grid-template-columns: repeat(auto-fill, 92px);
	gap: 4px;
}
.dve-table-style-heading {
	grid-column: 1 / -1;
	font-weight: 600;
	padding: 3px 4px;
	border-bottom: 1px solid var(--line);
}
.dve-table-style-gallery button {
	display: grid;
	justify-items: center;
	align-content: start;
	gap: 3px;
	padding: 4px;
	border: 1px solid transparent;
	border-radius: 3px;
	background: none;
	color: var(--ink);
	font: 11px var(--office-font, system-ui, sans-serif);
	white-space: normal;
	cursor: pointer;
}
.dve-table-style-gallery button:hover,
.dve-table-style-gallery button:focus-visible {
	border-color: var(--line);
	background: var(--accent-soft);
	outline: none;
}
.dve-table-style-gallery button[aria-selected='true'] {
	outline: 2px solid var(--blue);
	outline-offset: -2px;
}
.dve-table-style-gallery button:disabled {
	color: var(--muted);
	background: none;
	border-color: transparent;
	cursor: default;
}
/* New, Modify and Clear Table Style read as menu commands under the tiles, as Word's do. */
.dve-table-style-gallery > button {
	justify-items: start;
	padding: 5px 10px;
	font-size: 12px;
	text-align: left;
}
.dve-table-style-preview {
	display: grid;
	grid-template-columns: repeat(3, 1fr);
	width: 72px;
	font-size: 8px;
	color: #252423;
	background-color: #fff;
}
.dve-table-style-preview > span {
	text-align: center;
}
`;

// raw-css:src/docx/styles/ribbon-widgets.css?raw
var ribbon_widgets_default = `.dve-keytip {
	position: absolute;
	bottom: -2px;
	left: 50%;
	z-index: 70;
	transform: translateX(-50%);
	min-width: 16px;
	padding: 1px 4px;
	border: 1px solid var(--line);
	border-radius: 3px;
	background: var(--office-keytip-background, #fff);
	color: var(--office-keytip-foreground, #1f1f1f);
	font: 600 11px/14px var(--office-font, system-ui, sans-serif);
	text-align: center;
	pointer-events: none;
}

.ribbon-popover.dve-word-count {
	grid-template-columns: auto auto;
	gap: 4px 24px;
	padding: 10px 14px;
	color: var(--ink);
	font: 12px var(--office-font, system-ui, sans-serif);
}
.dve-word-count strong {
	text-align: right;
}
.dve-word-count-close {
	grid-column: 1 / -1;
	justify-self: end;
	margin-top: 2px;
	padding: 3px 8px;
	border: 1px solid var(--line);
	border-radius: 3px;
	background: var(--surface);
	color: var(--ink);
	font: inherit;
	cursor: pointer;
}

.ribbon-spinner {
	display: flex;
	align-items: center;
	justify-content: space-between;
	gap: 8px;
	width: 170px;
	font-size: 12px;
	white-space: nowrap;
}
.ribbon-panel[data-panel='Header & Footer'] .ribbon-group[data-label='Position'] {
	max-width: none;
}
.ribbon-panel[data-panel='Header & Footer'] .ribbon-group[data-label='Position'] .ribbon-spinner {
	width: auto;
	min-width: 280px;
}
.ribbon-panel[data-panel='Header & Footer'] .ribbon-spinner input {
	flex: none;
}
.ribbon-group .ribbon-spinner input {
	width: 64px;
	height: 24px;
	border: 1px solid var(--line);
	border-radius: 3px;
	background: var(--surface);
	color: var(--ink);
	font: 12px var(--office-font, system-ui, sans-serif);
}

/* Editable combo boxes (font family and size). */
.ribbon-combo {
	display: inline-flex;
	align-items: stretch;
	height: 26px;
	border: 1px solid var(--control-line);
	border-radius: 3px;
	background: var(--surface);
}
.ribbon-combo:focus-within {
	border-color: var(--blue);
	outline: 1px solid var(--blue);
}
.ribbon-combo.font-family-combo {
	width: 132px;
}
.ribbon-combo.font-size-combo {
	width: 58px;
}
.ribbon-combo input {
	flex: 1;
	min-width: 0;
	padding: 0 6px;
	border: 0;
	background: transparent;
	color: var(--ink);
	font: 12px var(--office-font, system-ui, sans-serif);
	outline: none;
}
/* Outranks the Font row's 28px button minimum (ribbon.css), which left "10.5" no room. */
.ribbon-group .ribbon-combo .ribbon-caret.ribbon-combo-caret {
	width: 18px;
	min-width: 18px;
	height: 100%;
	border-radius: 0;
}
.ribbon-popover.ribbon-list {
	display: flex;
	flex-direction: column;
	gap: 0;
	min-width: 160px;
	max-height: 280px;
	overflow-y: auto;
	padding: 4px 0;
}
.ribbon-list button[role='option'] {
	padding: 4px 12px;
	border: 0;
	background: none;
	color: var(--ink);
	font: 14px var(--office-font, system-ui, sans-serif);
	text-align: left;
	cursor: pointer;
}
.ribbon-list button[role='option']:hover,
.ribbon-list button[role='option']:focus-visible {
	background: var(--accent-soft);
	outline: none;
}
.ribbon-list button[aria-selected='true'] {
	color: var(--blue);
	font-weight: 600;
}

.ribbon-combo[data-dve-hidden] {
	display: none;
}

/* Tiles preview a style on paper, so a style's own colours stay legible in dark themes too. */
.ribbon-group .ribbon-gallery .style-tile {
	background: #fff;
	color: #1f1f1f;
}
.ribbon-group .ribbon-gallery .style-tile:hover:not(:disabled) {
	background: #f3f7fc;
	border-color: #a8c4e6;
}
.ribbon-group .ribbon-gallery .style-tile[aria-pressed='true'] {
	border-color: var(--blue);
	background: #e8f0fa;
}
.ribbon-gallery .style-name {
	color: #555;
}
.ribbon-group .ribbon-gallery .style-tile:disabled {
	opacity: 0.6;
}

/* Disabled controls look disabled, and keyboard focus is always visible. */
.ribbon-group button:disabled,
.ribbon-group select:disabled,
.ribbon-group input:disabled {
	opacity: 0.4;
	cursor: default;
}
.ribbon-menu:has(select:disabled),
.ribbon-combo:has(input:disabled),
.ribbon-spinner:has(input:disabled),
.ribbon-split:has(button:disabled) {
	opacity: 0.4;
}
.ribbon-menu:has(select:disabled):hover {
	border-color: transparent;
	background: none;
}
.ribbon-group button:focus-visible {
	outline: 2px solid var(--blue);
	outline-offset: -2px;
}
.ribbon-menu:has(select:disabled) select,
.ribbon-split:has(button:disabled) button:disabled {
	opacity: 1;
}

/* Dialog launcher: the small corner button of a group, as in Word. */
.ribbon-group {
	position: relative;
}
.ribbon-group .ribbon-launcher {
	position: absolute;
	right: 2px;
	bottom: 0;
	z-index: 1;
	display: inline-flex;
	align-items: center;
	justify-content: center;
	width: 14px;
	min-width: 14px;
	height: 14px;
	padding: 0;
	color: var(--muted);
}
.ribbon-group .ribbon-launcher:hover:not(:disabled) {
	color: var(--ink);
}

/* Forced colours: selected, current and pressed states keep a system highlight. */
@media (forced-colors: active) {
	.ribbon-list button[aria-selected='true'],
	.ribbon-group .ribbon-gallery .style-tile[aria-pressed='true'] {
		forced-color-adjust: none;
		border-color: Highlight;
		background: Highlight;
		color: HighlightText;
	}
}
`;

// raw-css:src/docx/styles/ribbon-styles-group.css?raw
var ribbon_styles_group_default = `/* Styles group: gallery, previous/next/more strip, expanded gallery and pane. */
.style-strip {
	display: flex;
	flex-direction: column;
	gap: 1px;
	width: 16px;
}
.ribbon-group .style-strip .style-strip-button {
	flex: 1;
	display: inline-flex;
	align-items: center;
	justify-content: center;
	width: 16px;
	min-width: 16px;
	height: 16px;
	min-height: 0;
	padding: 0;
	border-radius: 2px;
}
.ribbon-popover.styles-popover {
	display: block;
	max-height: min(70vh, 520px);
	max-width: 420px;
	overflow-y: auto;
	padding: 8px;
}
.styles-section-title {
	margin: 4px 2px 6px;
	color: var(--muted);
	font: 600 11px var(--office-font, system-ui, sans-serif);
}
.styles-grid {
	display: grid;
	grid-template-columns: repeat(4, 88px);
	gap: 4px;
}
.styles-popover .style-tile,
.dve-styles-pane .style-tile {
	display: flex;
	flex-direction: column;
	align-items: center;
	justify-content: space-between;
	height: 50px;
	padding: 4px 2px;
	border: 1px solid #d5d8dc;
	background: #fff;
	color: #1f1f1f;
	cursor: pointer;
}
.styles-popover .style-tile[aria-pressed='true'],
.dve-styles-pane .style-tile[aria-pressed='true'] {
	border-color: var(--blue);
	background: #e8f0fa;
}
.styles-popover .style-tile:hover:not(:disabled),
.dve-styles-pane .style-tile:hover:not(:disabled) {
	border-color: #a8c4e6;
	background: #f3f7fc;
}
.styles-commands {
	display: grid;
	gap: 2px;
	margin-top: 8px;
	padding-top: 6px;
	border-top: 1px solid var(--line);
}
.styles-command {
	display: flex;
	align-items: center;
	gap: 8px;
	padding: 6px 8px;
	border: 0;
	border-radius: 3px;
	background: none;
	color: var(--ink);
	font: 12px var(--office-font, system-ui, sans-serif);
	text-align: left;
	cursor: pointer;
}
.styles-command:hover:not(:disabled) {
	background: var(--accent-soft);
}
.styles-command:disabled {
	opacity: 0.4;
	cursor: default;
}
.dve-styles-pane {
	flex: none;
	width: 260px;
	min-height: 0;
	overflow-y: auto;
	padding: 10px 12px;
	border-left: 1px solid var(--line);
	background: var(--surface);
	color: var(--ink);
}
.dve-styles-pane[hidden] {
	display: none;
}
.dve-styles-pane-header {
	display: flex;
	align-items: center;
	justify-content: space-between;
}
.dve-styles-pane h2 {
	margin: 0;
	font-size: 15px;
	font-weight: 600;
}
.dve-styles-pane h3 {
	margin: 14px 0 6px;
	color: var(--muted);
	font: 600 11px var(--office-font, system-ui, sans-serif);
}
.dve-styles-pane-header button {
	border: 0;
	background: none;
	color: var(--muted);
	font-size: 18px;
	cursor: pointer;
}
.dve-styles-pane-list {
	display: grid;
	gap: 4px;
}
.dve-styles-pane-actions {
	display: flex;
	flex-wrap: wrap;
	gap: 6px;
	margin-block-start: 8px;
}
.dve-styles-pane-actions button {
	padding: 4px 7px;
	border: 1px solid var(--line);
	border-radius: 4px;
	background: var(--surface);
	color: var(--ink);
	font: inherit;
}
.dve-styles-pane-actions button:disabled {
	color: var(--muted);
}
.dve-style-dialog [hidden] {
	display: none;
}
.dve-styles-pane .style-tile {
	flex-direction: row;
	justify-content: space-between;
	height: 34px;
	padding: 2px 10px;
}
.dve-styles-pane .style-name {
	color: #555;
}

/* Forced colours: selected, current and pressed states keep a system highlight. */
@media (forced-colors: active) {
	.styles-popover .style-tile[aria-pressed='true'],
	.dve-styles-pane .style-tile[aria-pressed='true'] {
		forced-color-adjust: none;
		border-color: Highlight;
		background: Highlight;
		color: HighlightText;
	}
}
`;

// raw-css:src/docx/styles/ribbon-popups.css?raw
var ribbon_popups_default = `/* Editing: a row-height command with a caret menu, and the Go To panel. */
.ribbon-split-inline {
	display: flex;
	align-items: center;
	height: 22px;
}
.ribbon-group .ribbon-split-inline .ribbon-inline {
	flex: 1;
	width: auto;
}
.ribbon-menu.ribbon-menu-caret {
	flex: none;
	width: 18px;
	height: 22px;
	padding: 0;
	flex-direction: row;
	justify-content: center;
	align-items: center;
	gap: 0;
}
.ribbon-menu.ribbon-menu-caret > .ribbon-icon:last-of-type {
	margin-top: 0;
}
.ribbon-popover.go-to-panel {
	display: grid;
	grid-template-columns: minmax(0, 1fr);
	gap: 8px;
	width: 280px;
	padding: 10px;
}
.go-to-panel label {
	display: grid;
	gap: 4px;
	color: var(--muted);
	font: 11px var(--office-font, system-ui, sans-serif);
}
.go-to-panel select {
	height: 28px;
	border: 1px solid var(--line);
	border-radius: 3px;
	background: var(--surface);
	color: var(--ink);
}
.go-to-list {
	display: flex;
	flex-direction: column;
	max-height: 220px;
	overflow-y: auto;
}
.go-to-list button {
	overflow: hidden;
	padding: 5px 8px;
	border: 0;
	background: none;
	color: var(--ink);
	font: 13px var(--office-font, system-ui, sans-serif);
	text-align: left;
	text-overflow: ellipsis;
	cursor: pointer;
}
.go-to-list button:hover,
.go-to-list button:focus-visible {
	background: var(--accent-soft);
}
.go-to-list p {
	margin: 6px 8px;
	color: var(--muted);
	font-size: 12px;
}

/* Insert > Table size picker. */
.ribbon-popover.table-picker {
	display: grid;
	grid-template-columns: minmax(0, 1fr);
	gap: 8px;
	width: 206px;
	padding: 10px;
}
.table-picker-caption {
	color: var(--ink);
	font: 12px var(--office-font, system-ui, sans-serif);
}
.table-picker-grid {
	display: grid;
	grid-template-columns: repeat(10, 18px);
	gap: 2px;
	outline: none;
}
.table-picker-grid:focus-visible {
	outline: 2px solid var(--blue);
	outline-offset: 2px;
}
.table-picker-grid [role='gridcell'] {
	width: 18px;
	height: 18px;
	border: 1px solid var(--line);
	background: var(--surface);
	cursor: pointer;
}
.table-picker-grid [role='gridcell'].active {
	border-color: var(--blue);
	background: color-mix(in srgb, var(--blue) 22%, transparent);
}
.table-picker-custom {
	display: grid;
	grid-template-columns: 1fr 1fr;
	gap: 6px;
	padding-top: 6px;
	border-top: 1px solid var(--line);
}
.table-picker-custom label {
	display: grid;
	gap: 2px;
	color: var(--muted);
	font: 11px var(--office-font, system-ui, sans-serif);
}
.table-picker-custom input {
	height: 24px;
	border: 1px solid var(--line);
	border-radius: 3px;
	background: var(--surface);
	color: var(--ink);
}
.table-picker-insert {
	grid-column: 1 / -1;
	height: 26px;
	border: 1px solid var(--line);
	border-radius: 3px;
	background: var(--surface);
	color: var(--ink);
	cursor: pointer;
}
.table-picker-insert:hover {
	background: var(--accent-soft);
}

/* Colour picker: the shared office-ui-color-grid in a ribbon popover. */
.ribbon-popover.color-grid {
	display: block;
	padding: 4px;
}
.color-grid-input {
	position: absolute;
	width: 0;
	height: 0;
	padding: 0;
	border: 0;
	opacity: 0;
	pointer-events: none;
}

/* Layout galleries: page thumbnails with a name and detail, for Margins, Size, Orientation, Columns. */
.ribbon-menu-gallery select.ribbon-menu-input {
	pointer-events: none;
}
.ribbon-popover.ribbon-gallery-menu {
	display: flex;
	flex-direction: column;
	gap: 0;
	min-width: 220px;
	max-height: min(70vh, 460px);
	overflow-y: auto;
	padding: 4px;
}
.ribbon-gallery-menu button {
	display: flex;
	align-items: center;
	gap: 12px;
	padding: 6px 10px;
	border: 1px solid transparent;
	border-radius: 3px;
	background: none;
	color: var(--ink);
	font: 12px var(--office-font, system-ui, sans-serif);
	text-align: left;
	cursor: pointer;
}
.ribbon-gallery-menu button:hover,
.ribbon-gallery-menu button:focus-visible {
	border-color: var(--line);
	background: var(--accent-soft);
	outline: none;
}
.ribbon-gallery-menu button[aria-checked='true'] {
	border-color: var(--blue);
}
.ribbon-popover.picture-style-gallery {
	display: grid;
	width: min(522px, 92vw);
	grid-template-columns: repeat(auto-fit, minmax(72px, 1fr));
}
.picture-style-gallery button {
	padding: 3px;
	justify-content: center;
}
.gallery-words {
	display: flex;
	flex-direction: column;
	gap: 2px;
}
.gallery-name {
	font-weight: 600;
}
.gallery-detail {
	color: var(--muted);
	font-size: 11px;
}
.gallery-thumb {
	flex: none;
}
.gallery-thumb .thumb-page {
	fill: #fff;
	stroke: #8a8886;
	stroke-width: 0.8;
}
.gallery-thumb .thumb-line {
	stroke: #a19f9d;
	stroke-width: 1.2;
}

/* Collapsed groups: a narrow ribbon folds its rightmost groups into one dropdown button each. */
.ribbon-overflow-button {
	display: none !important;
}
.ribbon-group[data-collapsed] {
	width: auto !important;
	min-width: 0;
	max-width: none;
	flex-wrap: nowrap;
}
.ribbon-group[data-collapsed] > :not(.ribbon-overflow-button) {
	display: none !important;
}
.ribbon-group[data-collapsed] > .ribbon-overflow-button {
	display: flex !important;
	gap: 1px;
	padding-block: 2px;
}
.ribbon-group[data-collapsed] > button.ribbon-overflow-button {
	width: auto;
	min-width: 70px;
}
.ribbon-overflow-button > span {
	flex: none;
	min-width: min-content;
	max-width: 66px;
	max-height: 2lh;
	white-space: normal;
	text-wrap: balance;
	overflow-wrap: normal;
	word-break: keep-all;
}
.ribbon-overflow-button > svg {
	flex: none;
}
.ribbon-group[data-label='Header & Footer'] .ribbon-overflow-button > span {
	max-width: 88px;
}
.ribbon-group button.ribbon-overflow-button[aria-expanded='true'] {
	border-color: var(--line);
	background: var(--accent-soft);
}
.ribbon-popover.ribbon-overflow-panel {
	grid-template-columns: minmax(0, 1fr);
	padding: 6px 8px 2px;
}
.ribbon-overflow-panel .ribbon-group {
	height: 84px;
	max-width: none;
	padding-right: 2px;
	border: 0;
}
.ribbon-group[data-label='Breaks']:not([data-collapsed]) {
	max-width: none;
	flex-wrap: nowrap;
}
/* The overflow panel grows to fit its rows when the viewport requires wrapping. */
.ribbon-overflow-panel .ribbon-group:is([data-label='Arrange'], [data-label='Breaks']) {
	box-sizing: border-box;
	max-width: calc(100vw - 28px);
	height: auto;
	flex-wrap: wrap;
}
.ribbon-group[data-collapsed]::after {
	display: none;
}
/* The Language group's tall stack of fields reads as one column inside its dropdown. */
.ribbon-overflow-panel .ribbon-group.multilingual-controls {
	width: 300px !important;
	height: auto;
	max-height: min(70vh, 420px);
	flex-direction: column;
	flex-wrap: nowrap;
	align-items: stretch;
	padding-bottom: 20px;
	overflow-y: auto;
}
.gallery-thumb .thumb-edge-on {
	stroke: var(--ink);
	stroke-width: 1.6;
}
.gallery-thumb .thumb-edge-off {
	stroke: var(--muted);
	stroke-width: 1;
	stroke-dasharray: 1.5 1.5;
}
.gallery-thumb .thumb-line-dark {
	stroke: var(--ink);
}
.gallery-thumb .thumb-arrow {
	fill: none;
	stroke: var(--blue);
	stroke-width: 1.2;
}
.ribbon-gallery-menu .gallery-command {
	margin-top: 4px;
	padding-top: 8px;
	border-top: 1px solid var(--line);
	border-radius: 0;
}

/* Forced colours: selected, current and pressed states keep a system highlight. */
@media (forced-colors: active) {
	.table-picker-grid [role='gridcell'].active,
	.ribbon-gallery-menu button[aria-checked='true'] {
		forced-color-adjust: none;
		border-color: Highlight;
		background: Highlight;
		color: HighlightText;
	}
}
`;

// raw-css:src/docx/styles/ribbon-polish.css?raw
var ribbon_polish_default = `/* Ribbon polish: distinct pressed state and Word's accent hues on command icons. Loaded last. */
:host {
	--ribbon-accent-blue: var(--office-accent, #2563eb);
	--ribbon-accent-green: var(--office-info, #3b82f6);
	--ribbon-accent-red: var(--office-danger, #b91c1c);
	--ribbon-accent-orange: var(--office-warning, #d97706);
}

/* Pressed reads darker than hover, and pressing a control gives immediate feedback. */
.ribbon-group button[aria-pressed='true'] {
	border-color: var(--blue);
	background: var(--accent-soft);
}
.ribbon-group button[aria-pressed='true']:hover:not(:disabled) {
	background: var(--accent-soft);
}
.ribbon-group button:active:not(:disabled),
.ribbon-menu:active:not(:has(select:disabled)) {
	background: var(--accent-soft);
}

/* Accent hues (buttons only; a disabled control keeps its 0.4 opacity). */
.ribbon-icon[data-icon='table'],
.ribbon-icon[data-icon='find'],
.ribbon-icon[data-icon='replace'],
.ribbon-icon[data-icon='link'],
.ribbon-icon[data-icon='crossReference'],
.ribbon-icon[data-icon='toc'],
.ribbon-icon[data-icon='updateTable'],
.ribbon-icon[data-icon='header'],
.ribbon-icon[data-icon='footer'],
.ribbon-icon[data-icon='pageNumber'],
.ribbon-icon[data-icon='pageNumberIcon'],
.ribbon-icon[data-icon='margins'],
.ribbon-icon[data-icon='orientation'],
.ribbon-icon[data-icon='pageSize'],
.ribbon-icon[data-icon='columns'],
.ribbon-icon[data-icon='select'],
.ribbon-icon[data-icon='paste'],
.ribbon-icon[data-icon='borders'],
.ribbon-icon[data-icon='rowAbove'],
.ribbon-icon[data-icon='rowBelow'],
.ribbon-icon[data-icon='columnLeft'],
.ribbon-icon[data-icon='columnRight'] {
	color: var(--ribbon-accent-blue);
}
.ribbon-icon[data-icon='picture'],
.ribbon-icon[data-icon='formatPicture'],
.ribbon-icon[data-icon='formatPainter'],
.ribbon-icon[data-icon='accept'],
.ribbon-icon[data-icon='acceptAll'],
.ribbon-icon[data-icon='spelling'],
.ribbon-icon[data-icon='readAloud'] {
	color: var(--ribbon-accent-green);
}
.ribbon-icon[data-icon='reject'],
.ribbon-icon[data-icon='rejectAll'],
.ribbon-icon[data-icon='deleteRow'],
.ribbon-icon[data-icon='deleteColumn'],
.ribbon-icon[data-icon='deleteTable'],
.ribbon-icon[data-icon='deleteComment'],
.ribbon-icon[data-icon='clear'] {
	color: var(--ribbon-accent-red);
}
.ribbon-icon[data-icon='comment'],
.ribbon-icon[data-icon='comments'],
.ribbon-icon[data-icon='bookmark'],
.ribbon-icon[data-icon='caption'],
.ribbon-icon[data-icon='footnote'],
.ribbon-icon[data-icon='endnote'],
.ribbon-icon[data-icon='coverPage'] {
	color: var(--ribbon-accent-orange);
}

@media (forced-colors: none) {
	.ribbon-group button[data-table-command='look'][aria-pressed='true'] {
		background: var(--office-command-active, color-mix(in srgb, var(--blue) 15%, transparent));
		color: var(
			--office-accent-ink,
			light-dark(var(--blue), color-mix(in srgb, var(--blue) 60%, #fff))
		);
	}
}
.ribbon-group button[data-table-command='look'][aria-pressed='true'] .ribbon-icon {
	color: currentColor;
}

/* Icons never shrink to make room for a two-line caption, so every large icon is the same size. */
.ribbon-menu > .ribbon-icon,
.ribbon-large > .ribbon-icon {
	flex: none;
}

/* A two-line caption plus the caret must still fit the dropdown command's box. */
.ribbon-menu:not(
	.ribbon-menu-compact,
	.ribbon-menu-caret,
	.ribbon-menu-inline,
	.dve-table-inline-menu
) {
	gap: 1px;
	height: 72px;
	line-height: 1.1;
}
.ribbon-menu:not(
		.ribbon-menu-compact,
		.ribbon-menu-caret,
		.ribbon-menu-inline,
		.dve-table-inline-menu
	)
	> .ribbon-icon:last-of-type {
	margin-top: -3px;
}

/* Forced colours: selected, current and pressed states keep a system highlight. */
@media (forced-colors: active) {
	.ribbon-group button[aria-pressed='true'],
	.ribbon-group button[aria-pressed='true']:hover:not(:disabled) {
		forced-color-adjust: none;
		border-color: Highlight;
		background: Highlight;
		color: HighlightText;
	}
}
`;

// raw-css:src/docx/styles/ribbon-home-menus.css?raw
var ribbon_home_menus_default = `.ribbon-command-split {
	flex: none;
	height: 28px;
}
.ribbon-command-split .ribbon-menu.ribbon-menu-caret {
	width: 14px;
	height: 28px;
}
.ribbon-command-split-large {
	flex-direction: column;
	height: 74px;
}
.ribbon-group .ribbon-command-split-large .ribbon-large {
	height: 56px;
	min-height: 56px;
}
.ribbon-command-split-large .ribbon-menu.ribbon-menu-caret {
	width: 100%;
	height: 18px;
}
.ribbon-command-split[data-dve-hidden] {
	display: none;
}
`;

// raw-css:src/docx/styles/document.css?raw
var document_default = `.dve-revision-insert {
	color: var(--dve-revision-color, inherit);
	text-decoration: underline;
	text-decoration-color: var(--dve-revision-color, currentColor);
}
.dve-revision-delete {
	color: var(--dve-revision-color, inherit);
	text-decoration: line-through;
	text-decoration-color: var(--dve-revision-color, currentColor);
}
/* Moved text, like Word: green, double underline at the destination, double strike at the source. */
.dve-revision-move {
	--dve-revision-color: #2e7d32;
	text-decoration-style: double;
}
.ProseMirror .dve-revision-hidden {
	/* Review visibility takes precedence over picture/equation node-view display rules. */
	display: none !important;
}
[data-review-display]:not([data-review-display='all']) .dve-revision-insert,
[data-review-display]:not([data-review-display='all']) .dve-revision-delete,
.dve-revision-unshown .dve-revision-insert,
.dve-revision-insert.dve-revision-unshown {
	color: inherit;
	text-decoration: none;
}
[data-review-display]:not([data-review-display='all']) .dve-comment-range {
	background: transparent;
}
[data-review-display]:not([data-review-display='all']) [data-docx-comment-point] {
	display: none;
}
.dve-revision-format-markup {
	outline: 1px dotted currentColor;
	outline-offset: 2px;
}
/* A paragraph whose mark's change shows resolved runs on into the next paragraph, as in Word. */
.ProseMirror .dve-mark-merged,
.ProseMirror .dve-mark-merged + * {
	display: inline;
}
.dve-revision-pilcrow {
	font-family: Calibri, Carlito, Arial, sans-serif;
	user-select: none;
}
/* Tracked cell insertions, deletions and merges, in Word's default cell colours. */
[data-review-display='all'] td[data-cell-revision='cellInsert'] {
	background-color: #cce8ff;
}
[data-review-display='all'] td[data-cell-revision='cellDelete'] {
	background-color: #ffc8dc;
}
[data-review-display='all'] td[data-cell-revision='cellMerge'] {
	background-color: #fffacd;
}
/* Word's formatting balloon ("Formatted: Font: Bold") in the right margin of All Markup. */
.dve-format-balloon {
	position: absolute;
	right: 4px;
	z-index: 1;
	box-sizing: border-box;
	max-width: 1.25in;
	padding: 1px 4px;
	border: 1px dotted var(--dve-revision-color, #8a8a8a);
	border-radius: 2px;
	background: var(--office-paper, #fff);
	color: #505050;
	font:
		normal 7.5pt/1.25 Calibri,
		Carlito,
		Arial,
		sans-serif;
	text-align: left;
	text-indent: 0;
	white-space: pre-line;
	pointer-events: none;
	user-select: none;
}
[data-review-formatting='hidden'] .dve-format-balloon {
	display: none;
}
/* A table's "Formatted Table" change, marked in All Markup as its other formatting changes are. */
[data-review-display='all'] table.dve-revision-table {
	outline: 1px dotted currentColor;
	outline-offset: 3px;
}
.dve-comment-range {
	background: rgba(255, 212, 0, 0.28);
}
/* A comment at a point: a thin mark that takes no room from the text. */
[data-docx-comment-point] {
	display: inline-block;
	width: 2px;
	height: 1em;
	margin-right: -2px;
	vertical-align: text-bottom;
	background: rgba(230, 170, 0, 0.9);
}
.dve-paper {
	box-sizing: border-box;
	position: relative;
	flex: none;
	margin: 0 auto;
	background: var(--dve-page-color, var(--office-paper, #fff));
	color: #202124;
	box-shadow:
		0 1px 3px #20212430,
		0 4px 12px #20212420;
	outline: none;
	/* Single spacing and no paragraph gap unless the document's styles set them, as in Word. */
	font:
		11pt/1.2 Calibri,
		Carlito,
		Arial,
		sans-serif;
	/* Word joins no ligatures unless a run asks for them (w14:ligatures). */
	font-variant-ligatures: none;
	zoom: var(--dve-zoom, 1);
}
.dve-paper .ProseMirror {
	white-space: pre-wrap;
}
.dve-paper p {
	min-height: 1.2em;
	margin: 0;
	white-space: pre-wrap;
}
.dve-paper p:last-child {
	margin-bottom: 0;
}
/* The caret marks focus in the document, as in Word; no ring around the editable area. */
.dve-paper .ProseMirror:focus,
.dve-paper .ProseMirror:focus-visible {
	outline: none;
}
.dve-paper:focus {
	box-shadow:
		0 1px 3px #20212430,
		0 4px 12px #20212420,
		0 0 0 1px var(--blue);
}
/* Columns follow the table's grid and cell widths (equal when it has none), as Word lays them out;
   tables add no space around themselves. */
.dve-paper table {
	width: 100%;
	table-layout: fixed;
	border-collapse: collapse;
	margin: 0;
}
/* A Word cell width includes its margins, and a word wider than its cell breaks inside it, so
   Draft keeps a table as wide as Print Layout does (#322). */
.dve-paper td {
	box-sizing: border-box;
	min-width: 44px;
	border: var(--dve-cell-border, 1px dashed #c8c6c4);
	vertical-align: top;
	overflow-wrap: anywhere;
}
.dve-paper td p {
	margin: 0;
}
[data-table-gridlines] :is(.dve-paper td, .dve-print-cell) {
	outline: 1px dashed var(--line);
	outline-offset: -1px;
}
[data-table-draw] :is(.dve-paper td, .dve-print-cell) {
	cursor: crosshair;
}
[data-table-draw='draw'],
[data-table-draw='draw'] .ProseMirror {
	cursor: crosshair;
}
[data-table-draw='erase'] :is(.dve-paper td, .dve-print-cell) {
	cursor: cell;
}
.dve-table-draw-preview {
	position: fixed;
	z-index: 5;
	pointer-events: none;
	box-sizing: border-box;
	outline: 1px dashed var(--blue);
}
.dve-table-draw-status {
	position: absolute;
	width: 1px;
	height: 1px;
	overflow: hidden;
	clip-path: inset(50%);
	white-space: nowrap;
}
.dve-paper .dve-selected-table-cell {
	box-shadow: inset 0 0 0 2px var(--blue);
}
.dve-paper p[data-list-label]::before {
	content: attr(data-list-label);
	white-space: pre;
	-webkit-user-select: none;
	user-select: none;
}
.dve-paper p[data-list-marker]:not([data-list-marker=''])::before {
	content: attr(data-list-marker);
	position: absolute;
	left: var(--dve-marker-left);
	text-indent: 0;
	font-family: var(--dve-marker-family);
	font-size: var(--dve-marker-size);
	font-weight: var(--dve-marker-weight);
	font-style: var(--dve-marker-style);
	color: var(--dve-marker-color);
	text-decoration-line: var(--dve-marker-lines, none);
	text-decoration-style: var(--dve-marker-line-style, solid);
	text-transform: var(--dve-marker-case, none);
	background-color: var(--dve-marker-highlight, transparent);
	padding-right: var(--dve-marker-pad, 0);
}
/* A picture bullet replaces the marker text with its image, sized by the list-marker display. */
.dve-paper p[data-list-marker-picture]::before {
	content: '';
	display: block;
	width: var(--dve-marker-pic-w);
	height: var(--dve-marker-pic-h);
	background: var(--dve-marker-image) center / contain no-repeat;
}
.multilingual-controls {
	flex: 1 1 100%;
	align-items: flex-start;
	gap: 9px 14px;
}
.multilingual-language-control {
	display: grid;
	grid-template-columns: minmax(145px, 180px);
	gap: 4px;
	color: var(--muted);
	font-size: 11px;
}
.multilingual-language-control select,
.multilingual-language-control input {
	box-sizing: border-box;
	width: 180px;
}
.multilingual-language-control input {
	height: 26px;
	border: 1px solid var(--line);
	border-radius: 3px;
	background: var(--surface);
	padding: 0 7px;
	color: var(--ink);
	font: 11px var(--office-font, system-ui, sans-serif);
}
.multilingual-note {
	align-self: end;
	max-width: 240px;
	color: var(--muted);
	font-size: 11px;
}
@media (max-width: 650px) {
	.ribbon-panel {
		min-height: 96px;
		padding: 6px;
		gap: 4px;
	}
	.ribbon-group {
		padding-right: 7px;
	}
	.ribbon-panel[data-panel='Home'] .ribbon-group[data-label='Font'] {
		width: 340px;
	}
	.ribbon-panel[data-panel='Home'] .ribbon-group[data-label='Paragraph'] {
		width: 280px;
	}
	.ribbon-panel[data-panel='Home'] .ribbon-group[data-label='Editing'] {
		width: auto;
	}
	.ribbon-group button {
		min-width: 34px;
		min-height: 34px;
	}
	.ribbon-group select {
		max-width: min(150px, 42vw);
	}
	.dve-canvas {
		padding: 18px 8px 38px;
		align-items: flex-start;
	}
	.ribbon-group select.font-family-select {
		width: 120px;
		max-width: 38vw;
	}
	.ribbon-group select.font-size-select {
		width: 56px;
	}
	.ribbon-group select.spacing-select {
		width: min(128px, 36vw);
	}
	.ribbon-group select.line-spacing-select {
		width: min(112px, 32vw);
	}
}
.dve-break-marker {
	display: block;
	margin: 0.4em 0;
	padding: 2px 0;
	border-top: 1px dashed var(--muted);
	border-bottom: 1px dashed var(--muted);
	color: var(--muted);
	font-size: 10px;
	text-align: center;
	text-transform: uppercase;
	letter-spacing: 0.04em;
	-webkit-user-select: none;
	user-select: none;
}
.dve-note-reference {
	color: var(--blue);
	cursor: default;
}
.dve-header,
.dve-footer {
	box-sizing: border-box;
	width: 816px;
	max-width: 100%;
	margin: 0 auto;
	padding: 10px clamp(16px, 5vw, 70px);
	background: var(--surface);
	color: var(--muted);
	font:
		10pt/1.35 Calibri,
		Arial,
		sans-serif;
	font-variant-ligatures: none;
}
.dve-header {
	border-bottom: 1px dashed var(--line);
}
.dve-footer {
	border-top: 1px dashed var(--line);
}
.dve-header-footer-label {
	margin-bottom: 2px;
	color: var(--muted);
	font-size: 10px;
	text-transform: uppercase;
	letter-spacing: 0.04em;
}
.dve-notes-container {
	box-sizing: border-box;
	width: 816px;
	max-width: 100%;
	margin: 12px auto 0;
}
.dve-notes {
	box-sizing: border-box;
	padding: 10px clamp(16px, 5vw, 70px);
	background: var(--surface);
	border-top: 1px solid var(--line);
	font:
		10pt/1.35 Calibri,
		Arial,
		sans-serif;
	font-variant-ligatures: none;
}
.dve-notes-heading {
	margin: 0 0 6px;
	color: var(--ink);
	font-size: 12px;
}
.dve-note-list {
	margin: 0;
	padding: 0;
	list-style: none;
}
.dve-note-list li {
	display: flex;
	gap: 4px;
	align-items: baseline;
	margin-bottom: 4px;
}
.dve-note-marker {
	flex: none;
	color: var(--muted);
}
@media (prefers-reduced-motion: reduce) {
	* {
		scroll-behavior: auto !important;
	}
}

/* Print Layout: a read-only, paginated render kept beside the continuous
   editing surface (see print-layout.ts / print-layout-view.ts). */
`;

// raw-css:src/docx/styles/underline.css?raw
var underline_default = `/* Styled runs paint their own underline. Do not superimpose the semantic mark's single line. */
.ProseMirror u:has([data-run-props*='"underlineStyle"']) {
	text-decoration-line: none;
}
.ProseMirror [data-run-props*='"underlineStyle":"double"'] {
	--dve-underline-style: double;
}
.ProseMirror [data-run-props*='"underlineStyle":"dotted"'] {
	--dve-underline-style: dotted;
}
.ProseMirror [data-run-props*='"underlineStyle":"dash"'] {
	--dve-underline-style: dashed;
}
.ProseMirror [data-run-props*='"underlineStyle":"wave"'] {
	--dve-underline-style: wavy;
}
/* Inherited decorations sit inside direct run properties, including ranges sharing one u mark. */
.ProseMirror [data-run-props*='"underlineStyle"'] span[style*='text-decoration-line'] {
	text-decoration-style: var(--dve-underline-style, solid);
}
`;

// raw-css:src/docx/styles/print.css?raw
var print_default = `.dve-print-pages {
	display: flex;
	flex-direction: column;
	align-items: center;
	gap: 24px;
	margin: 0 auto;
	zoom: var(--dve-zoom, 1);
}
/* The view wraps the layout's own pages container; zoom the pair once, not twice. */
.dve-print-pages > .dve-print-pages {
	zoom: 1;
}
.dve-print-pages[hidden] {
	display: none;
}
.dve-print-page {
	position: relative;
	flex: none;
	background: var(--dve-page-color, var(--office-paper, #fff));
	/* A gradient, texture or picture page fill over the colour (print-page-fill.ts). */
	background-image: var(--dve-page-image, none);
	background-size: var(--dve-page-image-size, 100% 100%);
	background-repeat: var(--dve-page-image-repeat, no-repeat);
	color: #202124;
	box-shadow:
		0 1px 3px #20212430,
		0 4px 12px #20212420;
	overflow: hidden;
}
.dve-print-column {
	position: absolute;
	z-index: 1;
}
/* The frame and handles of a selected floating picture, as in Word. */
.dve-print-float-frame {
	position: absolute;
	z-index: 4;
	box-sizing: border-box;
	border: 1px solid var(--word, #2b579a);
	pointer-events: none;
}
.dve-print-float-handle {
	position: absolute;
	box-sizing: border-box;
	width: 9px;
	height: 9px;
	border: 1px solid var(--word, #2b579a);
	background: #fff;
	pointer-events: auto;
	touch-action: none;
}
.dve-print-float-handle[data-float-handle='nw'] {
	left: -5px;
	top: -5px;
}
.dve-print-float-handle[data-float-handle='n'] {
	left: calc(50% - 5px);
	top: -5px;
}
.dve-print-float-handle[data-float-handle='ne'] {
	right: -5px;
	top: -5px;
}
.dve-print-float-handle[data-float-handle='e'] {
	right: -5px;
	top: calc(50% - 5px);
}
.dve-print-float-handle[data-float-handle='se'] {
	right: -5px;
	bottom: -5px;
}
.dve-print-float-handle[data-float-handle='s'] {
	left: calc(50% - 5px);
	bottom: -5px;
}
.dve-print-float-handle[data-float-handle='sw'] {
	left: -5px;
	bottom: -5px;
}
.dve-print-float-handle[data-float-handle='w'] {
	left: -5px;
	top: calc(50% - 5px);
}
/* Floating pictures sit in front of text unless anchored behind it (wp:anchor/@behindDoc). */
.dve-print-float {
	z-index: 2;
}
.dve-print-float-behind {
	z-index: 0;
}
/*
 * A picture, shape or text box inside a tracked change (All Markup): outlined in the change's
 * colour (the author's, or --dve-revision-color set by a host), and faded when deleted, so a
 * deleted drawing and the inserted one replacing it can be told apart where they overlap.
 */
.dve-print-revised-drawing.dve-revision-insert,
.dve-print-revised-drawing.dve-revision-delete {
	color: inherit;
	text-decoration: none;
	outline: 2px solid var(--dve-revision-color, var(--dve-print-revision-author-color, currentColor));
	outline-offset: 1px;
}
.dve-print-revised-drawing.dve-revision-delete {
	outline-style: dashed;
	opacity: 0.5;
}
.dve-print-picture-missing {
	box-sizing: border-box;
	border: 1px dashed #8a8886;
	background: #f3f2f1;
}
.dve-print-chart {
	overflow: hidden;
	background: #fff;
}
.dve-print-chart.dve-print-shape {
	overflow: visible;
	background: none;
}
.dve-print-chart > svg {
	display: block;
	width: 100%;
	height: 100%;
}
/* A text box's lines as the page engine laid them out, clipped to its text rectangle as Word clips
 * the text that overflows a box; clicks reach the shape. */
.dve-print-text-box {
	position: absolute;
	overflow: hidden;
	pointer-events: none;
}
.dve-print-text-box-text {
	position: absolute;
	left: 0;
	top: 0;
	transform-origin: 0 0;
}
/* A shape's SVG is drawn at the shape's size, at least 1px: a vertical or horizontal line has a
 * zero extent, and stretching the SVG to its box would leave no room to draw it. */
.dve-print-chart.dve-print-shape > svg {
	width: auto;
	height: auto;
}
.dve-print-chart-frame {
	display: grid;
	place-items: center;
	color: #605e5c;
	font-size: 11px;
}
.dve-print-block {
	position: absolute;
	left: 0;
	width: 100%;
}
.dve-print-line {
	position: absolute;
	left: 0;
	width: 100%;
	font:
		11pt/1.2 Calibri,
		Arial,
		sans-serif;
	cursor: text;
}
.dve-print-line-revised::before {
	content: '';
	position: absolute;
	top: 0;
	bottom: 0;
	left: var(--dve-change-bar-left);
	border-left: 1px solid currentColor;
	pointer-events: none;
}
.dve-print-line > span {
	position: absolute;
	top: 0;
}
/*
 * A text fragment's baseline sits exactly --dve-print-baseline below its box's top (#443). The
 * empty inline-block's bottom is the line's baseline, and with no line height the text adds
 * nothing above it, so the browser's whole-pixel rounding of the font's ascent and descent
 * cannot move the text (print-layout.ts sets the box's height).
 */
.dve-print-text {
	line-height: 0;
}
.dve-print-text::before {
	content: '';
	display: inline-block;
	height: var(--dve-print-baseline);
	vertical-align: baseline;
}
.dve-print-content-control-tag {
	user-select: none;
}
/* The outline, marker and title are SVG in points, as Word prints them (print-content-control-tag.ts). */
.dve-print-content-control-tag-shape {
	position: absolute;
	top: 0;
	left: 0;
}
.dve-print-row {
	position: absolute;
	left: 0;
	width: 100%;
}
/* Cells sit at their grid positions; borders come from the document (Word prints no gridlines). */
.dve-print-cell {
	position: absolute;
	top: 0;
	box-sizing: border-box;
}
.dve-print-cell-content {
	position: absolute;
	bottom: 0;
}
@media print {
	.dve-print-story-cue {
		display: none !important;
	}
	/* The title bar does not print either, so the pages start at the top of the sheet. */
	.dve-titlebar,
	[data-quick-access-row],
	.dve-ribbon,
	.dve-status,
	.multilingual-controls {
		display: none !important;
	}
	.dve-canvas {
		overflow: visible !important;
		padding: 0 !important;
	}
	.dve-paper {
		display: none !important;
	}
	.dve-print-pages {
		gap: 0 !important;
		zoom: 1 !important;
	}
	.dve-print-page {
		/* Like Word, page colours are not printed unless asked for. */
		background: #fff !important;
		box-shadow: none !important;
		break-after: page;
	}
}
.dve-print-header,
.dve-print-footer {
	position: absolute;
	color: var(--ink);
	font-size: 11pt;
	pointer-events: none;
}
/* Header and footer editing in place on a page: the body dims, like Word. */
.dve-print-story-editing .dve-print-block {
	opacity: 0.45;
}
/* customization.headerFooterCues, on screen only: headers and footers fade while the body is
 * edited, and an open story is marked by a dashed line and a tab on every page, like Word. */
@media screen {
	.dve-print-header-footer-cues:not(.dve-print-story-editing)
		:is(.dve-print-header, .dve-print-footer, .dve-print-float[data-story]) {
		opacity: 0.5;
	}
	.dve-print-header-footer-cues
		:is(.dve-print-header, .dve-print-footer).dve-header-footer-editing {
		outline: none;
	}
}
.dve-print-story-cue {
	position: absolute;
	left: 0;
	right: 0;
	z-index: 4;
	height: 0;
	border-top: 1px dashed var(--word);
	pointer-events: none;
}
.dve-print-story-cue-label {
	position: absolute;
	top: 0;
	padding: 1px 6px;
	border: 1px solid var(--word);
	border-top: none;
	border-radius: 0 0 3px 3px;
	background: color-mix(in srgb, var(--word) 12%, #fff);
	color: var(--word-strong);
	font: 11px/1.4 var(--office-font, system-ui, sans-serif);
	white-space: nowrap;
}
.dve-print-story-cue[data-kind='footer'] .dve-print-story-cue-label {
	top: auto;
	bottom: 0;
	border-top: 1px solid var(--word);
	border-bottom: none;
	border-radius: 3px 3px 0 0;
}
.dve-print-story-cue[data-active] .dve-print-story-cue-label {
	background: var(--word);
	color: #fff;
}
.dve-print-header.dve-header-footer-editing,
.dve-print-footer.dve-header-footer-editing {
	pointer-events: auto;
	cursor: text;
	z-index: 3;
}

/* Complex field begin/code/separate/end markers: kept in the document, never shown. */
.dve-field-marker {
	display: inline;
	font-size: 0;
}

/* Toggle Field Codes (Alt+F9, Shift+F9): a field draws \`{ code }\` in place of its result. */
.dve-field-marker.dve-field-code-open,
.dve-field-marker.dve-field-code,
.dve-field-marker.dve-field-code-close {
	font-size: inherit;
	white-space: pre-wrap;
}
.dve-field-marker.dve-field-code-open::before {
	content: '{';
}
.dve-field-marker.dve-field-code::before {
	content: attr(data-field-code);
}
.dve-field-marker.dve-field-code-close::before {
	content: '}';
}
.dve-field-code-text {
	white-space: pre-wrap;
}
.dve-field-code-hidden {
	display: none;
}

/* TOC entries link to hidden _Toc bookmarks; Word draws them in the entry's style, not as links. */
a.dve-link[data-anchor^='_Toc'] {
	color: inherit;
	text-decoration: none;
}

/* Tabs sized to Word's tab stops by tab-stops-view.ts; leaders fill the tab's width. */
.dve-tab {
	display: inline-block;
	overflow: hidden;
	white-space: pre;
	vertical-align: baseline;
	text-indent: 0;
}
.dve-tab-leader-dot,
.dve-tab-leader-middleDot {
	background-image: radial-gradient(circle, currentColor 0.8px, transparent 1.1px);
	background-size: 4px 4px;
	background-repeat: repeat-x;
	background-position: right 0 bottom 0.25em;
}
.dve-tab-leader-hyphen {
	background-image: linear-gradient(to right, currentColor 50%, transparent 50%);
	background-size: 6px 1px;
	background-repeat: repeat-x;
	background-position: right 0 bottom 0.4em;
}
.dve-tab-leader-underscore,
.dve-tab-leader-heavy {
	border-bottom: 1px solid currentColor;
}
.dve-tab-leader-heavy {
	border-bottom-width: 2px;
}

/* Footnotes above the bottom margin; the separator is Word's 2-inch rule. */
.dve-print-footnotes {
	position: absolute;
	z-index: 1;
}
.dve-print-footnote-separator {
	position: absolute;
	top: -7px;
	left: 0;
	width: 192px;
	border-top: 1px solid currentColor;
}
.dve-print-footnote-continuation-separator {
	width: 100%;
}
.dve-print-footnote {
	position: absolute;
	left: 0;
	width: 100%;
}

/* A note edited in place on its page: its number stays beside the editor. */
.dve-print-note-container.dve-header-footer-editing {
	display: flex;
	align-items: flex-start;
	gap: 0.25em;
	z-index: 3;
	cursor: text;
}
.dve-print-note-container .dve-header-footer-editor {
	flex: 1 1 auto;
	min-width: 0;
}
.dve-print-note-label {
	font-size: 0.65em;
	line-height: 1.4;
	vertical-align: baseline;
}

[data-print-view] .dve-notes-container {
	display: none;
}
/* Every page draws its own header and footer: the continuous surface's previews give way, unless
 * one hosts the story editor (Insert > Header > Edit Header, a Header & Footer option change). */
[data-print-view] > :is(.dve-header, .dve-footer):not(:has(.dve-header-footer-editing)) {
	display: none;
}

/* Word draws superscript and subscript at about two thirds size without growing the line. */
.dve-paper sup,
.dve-paper sub {
	font-size: 0.65em;
	line-height: 0;
}
/* Exact-height rows clip content that does not fit, as Word does. */
.dve-print-cell {
	overflow: hidden;
}
.dve-print-paragraph-frame {
	position: absolute;
	top: 0;
	box-sizing: border-box;
}

.dve-print-paragraph-shadow {
	position: absolute;
}

/* View > Multiple Pages: Print Layout's sheets sit side by side and wrap, instead of one column. */
.dve-canvas[data-multipage] .dve-print-pages {
	flex-direction: row;
	flex-wrap: wrap;
	align-items: flex-start;
	justify-content: center;
}

/* Layout > Line Numbers: numbers in the left margin, one per printed line. */
.dve-print-line-number {
	position: absolute;
	width: 40px;
	text-align: right;
	font: 10px var(--office-font, system-ui, sans-serif);
	color: #444;
	pointer-events: none;
}

/* Native input stays mounted while page geometry supplies the visible selection. */
.dve-paper.dve-print-input {
	position: fixed;
	top: 0;
	left: 0;
	margin: 0;
	opacity: 0;
	max-height: 1px;
	overflow: hidden;
	pointer-events: none;
	z-index: -1;
}
.dve-print-pages {
	position: relative;
}
.dve-canvas[data-mail-merge-preview] > :not(.dve-mailings-record, [data-merge-projection]) {
	display: none;
}
.dve-mailings-record {
	display: block;
	text-align: center;
}
@media screen {
	:host([data-highlight-merge-fields])
		:is(
			[data-merge-field],
			[data-field^='MERGEFIELD ' i],
			[data-field^='ADDRESSBLOCK' i],
			[data-field^='GREETINGLINE' i]
		) {
		background-color: var(--office-selected) !important;
	}
}
@media print {
	.dve-mailings-record {
		display: none;
	}
}
.dve-print-selection-layer {
	position: absolute;
	inset: 0;
	pointer-events: none;
	z-index: 3;
}
.dve-print-caret,
.dve-print-selection,
.dve-print-editable-control,
.dve-print-field-shading,
.dve-print-decoration {
	position: absolute;
	pointer-events: none;
}
.dve-print-caret {
	background: currentColor;
	animation: dve-print-caret-blink 1s step-end infinite;
}
.dve-print-selection {
	background: Highlight;
	opacity: 0.3;
}
/* highlightEditableControls: the content controls the reader can type in. */
.dve-print-editable-control {
	background: var(--dve-editable-control, rgba(43, 87, 154, 0.12));
}
/* fieldShading: Word's grey field shading (#d9d9d9 over white). */
.dve-print-field-shading {
	background: var(--dve-field-shading, rgba(0, 0, 0, 0.15));
}
/* decorations: the host styles each box through its part, docx-editor::part(<className>). */
/* A border the host adds stays inside the box, so a block box keeps to the text area. */
.dve-print-decoration {
	box-sizing: border-box;
}
@keyframes dve-print-caret-blink {
	50% {
		opacity: 0;
	}
}
/* reveal(): a highlight that fades out (print-reveal.ts removes it after the same time). */
.dve-print-reveal-layer {
	position: absolute;
	inset: 0;
	pointer-events: none;
	z-index: 3;
}
.dve-print-reveal {
	position: absolute;
	background: var(--office-accent, #2b579a);
	opacity: 0;
	animation: dve-print-reveal 1.6s ease-out;
}
@keyframes dve-print-reveal {
	0%,
	60% {
		opacity: 0.35;
	}
	100% {
		opacity: 0;
	}
}
@media print {
	.dve-print-input,
	.dve-print-selection-layer,
	.dve-print-reveal-layer {
		display: none !important;
	}
}
/* In-place text editing of a floating shape or text box. */
.dve-print-float-text {
	position: absolute;
	z-index: 5;
	box-sizing: border-box;
	padding: 4px 7px;
	resize: none;
	overflow: auto;
	border: 1px dashed var(--word, #2b579a);
	background: rgb(255 255 255 / 0.85);
	color: #000;
	font:
		14.67px Calibri,
		Arial,
		sans-serif;
	text-align: center;
}
`;

// raw-css:src/docx/styles/chrome-titlebar.css?raw
var chrome_titlebar_default = `.dve-frame {
	position: relative;
	border: 0;
	box-shadow: none;
}
.dve-icon {
	flex: none;
}
.dve-icon-button {
	display: inline-flex;
	align-items: center;
	justify-content: center;
	min-width: 28px;
	height: 28px;
	padding: 0 6px;
	border: 0;
	border-radius: var(--dve-radius, var(--office-radius, 4px));
	background: none;
	color: inherit;
	cursor: pointer;
}
.dve-icon-button:hover:not(:disabled),
.dve-icon-button[aria-pressed='true'] {
	background: var(--word-soft);
}
.dve-icon-button:disabled {
	opacity: 0.4;
	cursor: default;
}

/* Title bar: drawn by the shared office-ui-title-bar; these colour it. */
.dve-titlebar,
[part='quick-access-toolbar'] {
	flex: none;
	--office-title-bar-height: 40px;
	--office-title-bar-background: var(--chrome);
	--office-title-bar-border: var(--line);
	--office-title-bar-mark-background: var(--word);
	--office-title-bar-mark-foreground: var(
		--dve-primary-foreground,
		var(--office-accent-foreground, #fff)
	);
}

/* Forced colours: selected, current and pressed states keep a system highlight. */
@media (forced-colors: active) {
	.dve-icon-button[aria-pressed='true'] {
		forced-color-adjust: none;
		border-color: Highlight;
		background: Highlight;
		color: HighlightText;
	}
}
`;

// raw-css:src/docx/styles/backstage.css?raw
var backstage_default = `/* Backstage: the shared office-ui-backstage draws the frame; these colour it and style the pages. */
.dve-backstage {
	--office-backstage-nav-width: 220px;
	--office-backstage-nav-background: var(--word);
	--office-backstage-nav-foreground: var(
		--dve-primary-foreground,
		var(--office-accent-foreground, #fff)
	);
	--office-backstage-item-hover: var(--word-strong);
	z-index: 40;
	background: var(--surface);
}
.dve-backstage-content {
	overflow: auto;
	padding: 28px 40px;
	color: var(--ink);
}
.dve-backstage-content h2 {
	margin: 0 0 20px;
	font-size: 30px;
	font-weight: 300;
}
.dve-backstage-content h3 {
	margin: 24px 0 10px;
	font-size: 15px;
	font-weight: 600;
}
.dve-backstage-facts {
	display: grid;
	grid-template-columns: max-content minmax(0, 1fr);
	gap: 6px 24px;
	margin: 0;
}
.dve-backstage-facts dt {
	color: var(--muted);
}
.dve-backstage-facts dd {
	margin: 0;
	overflow-wrap: anywhere;
}
.dve-compatibility-notes {
	display: grid;
	gap: 8px;
	max-width: 760px;
	margin: 0;
	padding: 0;
	list-style: none;
}
.dve-compatibility-notes li {
	display: flex;
	gap: 8px;
	padding: 10px 12px;
	border: 1px solid var(--line);
	border-radius: 6px;
	line-height: 1.45;
}
.dve-compatibility-notes .dve-icon {
	margin-top: 2px;
	color: #b7791f;
}
.dve-backstage-tile {
	display: inline-flex;
	flex-direction: column;
	gap: 8px;
	padding: 8px;
	border: 1px solid transparent;
	border-radius: 6px;
	background: none;
	color: var(--ink);
	font: inherit;
	cursor: pointer;
}
.dve-backstage-tile:hover {
	border-color: var(--line);
	background: var(--word-soft);
}
.dve-backstage-tile-preview {
	width: 150px;
	height: 190px;
	border: 1px solid var(--line);
	background: #fff;
	box-shadow: 0 1px 3px #0002;
}
.dve-backstage-primary {
	padding: 8px 18px;
	border: 0;
	border-radius: var(--dve-radius, var(--office-radius, 4px));
	background: var(--word);
	color: var(--dve-primary-foreground, var(--office-accent-foreground, #fff));
	font: inherit;
	cursor: pointer;
}
.dve-backstage-muted {
	color: var(--muted);
}

.dve-backstage-title {
	margin: 0 0 4px;
	font-size: 26px;
	font-weight: 400;
	overflow-wrap: anywhere;
}
.dve-backstage-columns {
	display: grid;
	grid-template-columns: minmax(0, 1fr) 300px;
	gap: 40px;
	align-items: start;
}
.dve-backstage-properties {
	padding: 4px 0 0 24px;
	border-left: 1px solid var(--line);
}
.dve-backstage-properties h3 {
	margin-top: 0;
}
.dve-backstage-card {
	display: flex;
	align-items: center;
	justify-content: space-between;
	gap: 24px;
	max-width: 760px;
	margin-bottom: 12px;
	padding: 14px 18px;
	border: 1px solid var(--line);
	border-radius: 6px;
}
.dve-backstage-card h3 {
	margin: 0 0 4px;
}
.dve-backstage-card p {
	margin: 0;
}
.dve-backstage-field {
	display: grid;
	gap: 4px;
	max-width: 420px;
	margin-bottom: 14px;
	color: var(--muted);
	font-size: 12px;
}
.dve-backstage-field input,
.dve-backstage-field select {
	height: 32px;
	padding: 0 8px;
	border: 1px solid var(--line);
	border-radius: var(--dve-radius, var(--office-radius, 4px));
	background: var(--surface);
	color: var(--ink);
	font: 14px var(--office-font, system-ui, sans-serif);
}
.dve-backstage-home-actions {
	display: flex;
	flex-wrap: wrap;
	gap: 12px;
	margin: 24px 0;
}
.dve-backstage-toggle {
	display: flex;
	align-items: center;
	gap: 12px;
}
.dve-backstage-toggle input {
	width: 18px;
	height: 18px;
}
@media (max-width: 760px) {
	.dve-backstage-content {
		padding: 20px;
	}
	.dve-backstage-card {
		align-items: stretch;
		flex-direction: column;
	}
	.dve-backstage-columns {
		grid-template-columns: minmax(0, 1fr);
	}
	.dve-backstage-properties {
		padding-left: 0;
		border-left: 0;
	}
}

/* File > Options > Customize Ribbon: one block per tab, one fieldset per group, a checkbox per command. */
.dve-options-note {
	margin: 0 0 8px;
	color: var(--muted);
	font-size: 11px;
}
.dve-options-action {
	margin: 0 0 8px;
	padding: 6px 11px;
	border: 1px solid var(--line);
	border-radius: var(--dve-radius, var(--office-radius, 4px));
	background: transparent;
	color: inherit;
	font: inherit;
	font-size: 12px;
	cursor: pointer;
}
.dve-customize-tab h3 {
	margin: 14px 0 4px;
	padding-bottom: 2px;
	border-bottom: 1px solid var(--line);
	color: var(--muted);
	font-size: 10px;
	font-weight: 700;
	letter-spacing: 0.04em;
	text-transform: uppercase;
}
.dve-customize-group {
	margin: 0 0 8px;
	padding: 6px 10px 8px;
	border: 1px solid var(--line);
	border-radius: var(--dve-radius, var(--office-radius, 4px));
}
.dve-customize-group legend {
	padding: 0 4px;
	color: var(--muted);
	font-size: 11px;
}
.dve-customize-group legend {
	display: flex;
	align-items: center;
	gap: 2px;
}
.dve-customize-group legend span {
	margin-right: 4px;
}
.dve-customize-list {
	columns: 2 240px;
	column-gap: 16px;
}
.dve-customize-item {
	display: flex;
	align-items: center;
	break-inside: avoid;
}
.dve-customize-row {
	display: inline-flex;
	flex: 1;
	align-items: center;
	gap: 6px;
	padding: 2px 4px 2px 0;
	font-size: 12px;
}
.dve-customize-move {
	min-width: 20px;
	height: 20px;
	padding: 0 3px;
	border: 1px solid transparent;
	border-radius: var(--dve-radius, var(--office-radius, 4px));
	background: transparent;
	color: var(--muted);
	font: inherit;
	font-size: 11px;
	line-height: 1;
	cursor: pointer;
}
.dve-customize-move:hover:not(:disabled),
.dve-customize-move:focus-visible {
	border-color: var(--line);
	color: inherit;
}
.dve-customize-move:disabled {
	opacity: 0.35;
	cursor: default;
}
`;

// raw-css:src/docx/styles/status-dialogs.css?raw
var status_dialogs_default = `/* Status bar: drawn by the shared office-ui-status-bar; this only places it in the frame. */
.dve-status {
	display: block;
	flex: none;
	min-width: 0;
	border-top: 1px solid var(--line);
}

@media (max-width: 760px) {
	.dve-backstage-content {
		padding: 20px;
	}
}

/* Dialogs: the shared office-ui-dialog draws the modal frame; these style the fields inside it. */
.dve-dialog {
	--office-dialog-width: min(440px, calc(100vw - 32px));
}
/* The fields are the dialog's light-DOM children, laid out in the shared body. */
.dve-dialog > :not([slot]) + :not([slot]) {
	margin-top: 10px;
}
.dve-dialog label {
	display: grid;
	gap: 4px;
	color: var(--muted);
	font-size: 12px;
}
.dve-dialog input,
.dve-dialog select {
	height: 30px;
	padding: 0 8px;
	border: 1px solid var(--line);
	border-radius: var(--dve-radius, var(--office-radius, 4px));
	background: var(--surface);
	color: var(--ink);
	font: inherit;
}
.dve-dialog-actions {
	display: flex;
	justify-content: flex-end;
	gap: 8px;
}
.dve-dialog-actions button {
	min-height: 30px;
	padding: 0 14px;
	border: 1px solid var(--line);
	border-radius: var(--dve-radius, var(--office-radius, 4px));
	background: var(--surface);
	color: var(--ink);
	font: inherit;
	cursor: pointer;
}
.dve-dialog-actions .dve-dialog-primary {
	border-color: var(--word);
	background: var(--word);
	color: var(--dve-primary-foreground, var(--office-accent-foreground, #fff));
}
.dve-dialog-actions button:disabled {
	opacity: 0.55;
	cursor: default;
}
`;

// raw-css:src/docx/styles/document-inspector.css?raw
var document_inspector_default = `/* File > Info > Inspect Document: Word's Document Inspector list of categories and results. */
.dve-inspector-dialog {
	--dve-inspector-width: 34rem;
}
.dve-inspector-dialog .dve-inspector-intro {
	margin: 0 0 8px;
	color: var(--ink);
}
.dve-inspector-dialog .dve-inspector-list {
	display: flex;
	flex-direction: column;
	gap: 0;
	max-width: var(--dve-inspector-width);
	max-height: 60vh;
	overflow-y: auto;
	border: 1px solid var(--line);
	border-radius: var(--dve-radius, var(--office-radius, 4px));
	background: var(--surface);
}
.dve-inspector-dialog .dve-inspector-row {
	display: flex;
	align-items: flex-start;
	gap: 10px;
	padding: 10px 12px;
	border-bottom: 1px solid var(--line);
	color: var(--ink);
}
.dve-inspector-dialog .dve-inspector-row:last-child {
	border-bottom: 0;
}
.dve-inspector-dialog .dve-dialog-check.dve-inspector-row input {
	margin-top: 2px;
}
.dve-inspector-dialog .dve-inspector-text {
	display: flex;
	flex: 1;
	flex-direction: column;
	gap: 2px;
	min-width: 0;
}
.dve-inspector-dialog .dve-inspector-description,
.dve-inspector-dialog .dve-inspector-note {
	color: var(--muted);
}
.dve-inspector-dialog .dve-inspector-findings {
	margin: 2px 0 0;
	padding-left: 18px;
	color: var(--muted);
}
.dve-inspector-dialog .dve-inspector-mark {
	display: inline-grid;
	flex: none;
	place-items: center;
	width: 18px;
	height: 18px;
	border-radius: 50%;
	font-weight: 700;
	font-size: 12px;
	line-height: 1;
}
.dve-inspector-dialog .dve-inspector-result[data-state='found'] .dve-inspector-mark {
	background: var(--word);
	color: var(--dve-primary-foreground, var(--office-accent-foreground, #fff));
}
.dve-inspector-dialog .dve-inspector-result[data-state='clear'] .dve-inspector-mark {
	border: 1px solid var(--line);
	color: var(--word);
}
.dve-inspector-dialog .dve-inspector-result > button {
	flex: none;
	align-self: center;
}
@media (max-width: 480px) {
	.dve-inspector-dialog .dve-inspector-result {
		flex-wrap: wrap;
	}
	.dve-inspector-dialog .dve-inspector-result > button {
		margin-left: 28px;
	}
}
`;

// raw-css:src/docx/styles/chrome-document.css?raw
var chrome_document_default = `/* Links, pictures and hidden text in the document */
/* An equation is as tall as its typeset maths, and never shorter than a line of text. */
.dve-equation {
	display: inline-block;
	vertical-align: middle;
	max-width: 100%;
	min-height: 1.2em;
	line-height: normal;
	font-family: 'Cambria Math', math, serif;
}
.dve-equation math {
	display: inline math;
	font-size: inherit;
}
.dve-equation-display {
	display: block;
	width: fit-content;
	min-width: 2em;
	margin: 0.5em auto;
	text-align: center;
}
.dve-equation-display math {
	display: block math;
}
/* The equation the editor is open on: a light band on the page's own colours, in any theme. */
.dve-paper .dve-equation.ProseMirror-selectednode {
	outline: 1px dotted #2b579a;
	background: rgb(43 87 154 / 0.1);
	color: inherit;
}
/* Room under it for the editing box, so the box never covers the lines after it. */
.dve-paper .dve-equation.dve-equation-editing {
	margin-bottom: calc(var(--dve-equation-editor-height, 36px) + 8px);
}
.dve-equation-unavailable {
	color: var(--muted);
	font-size: 0.85em;
}
.dve-paper a.dve-link {
	color: var(--office-canvas-link, #0563c1);
	text-decoration: underline;
	cursor: text;
}
.dve-paper img.dve-image {
	max-width: 100%;
	height: auto;
	vertical-align: bottom;
}
.dve-paper .dve-image-placeholder {
	display: inline-grid;
	place-items: center;
	border: 1px dashed var(--line);
	background: var(--canvas);
	color: var(--muted);
	font-size: 11px;
}
/* Charts: painted from the cached values in the chart part; selected like a picture. */
.dve-paper .dve-chart {
	display: inline-block;
	vertical-align: bottom;
	max-width: 100%;
	overflow: hidden;
	background: #fff;
}
/* The chart's frame carries the selection outline and the corner resize handle. */
.dve-paper .dve-chart-frame {
	position: relative;
	display: inline-block;
	vertical-align: bottom;
	max-width: 100%;
	line-height: 0;
}
.dve-paper .dve-chart-selected {
	outline: 2px solid var(--word);
	outline-offset: 1px;
}
.dve-chart-selected .dve-picture-handle {
	display: block;
}
/* The chart Format pane, docked beside the page like Word's task panes. */
.dve-chart-format-pane {
	flex: none;
	width: 300px;
	min-height: 0;
	overflow-y: auto;
	border-left: 1px solid var(--line);
	background: var(--surface);
	color: var(--ink);
}
.dve-chart-format-pane[hidden] {
	display: none;
}
.dve-chart-dialog office-ui-chart-picker,
.dve-chart-data-dialog office-ui-chart-data-sheet {
	display: block;
	min-width: min(640px, 80vw);
}
.dve-paper .dve-chart > svg {
	display: block;
	width: 100%;
	height: 100%;
}
.dve-paper .dve-image-placeholder:has(.dve-textbox-line) {
	place-items: start;
	align-content: start;
	overflow: hidden;
	padding: 4px 6px;
	box-sizing: border-box;
	text-align: left;
	border-style: solid;
}
.dve-paper .dve-textbox-line {
	display: block;
	color: var(--text, #1f1f1f);
	font-size: 12px;
}
.dve-paper:not([data-show-hidden]) .dve-hidden-text {
	display: none;
}
.dve-paper[data-show-hidden] .dve-hidden-text {
	opacity: 0.55;
	text-decoration: underline dotted;
}
/* Show bookmarks: Word's grey brackets on the page, and an I-beam for an empty bookmark */
.dve-paper:not([data-show-bookmarks]) .dve-bookmark-mark {
	display: none;
}
.dve-paper[data-show-bookmarks] .dve-bookmark-mark {
	color: #7f7f7f;
	font-weight: bold;
	pointer-events: none;
	user-select: none;
}
.dve-paper[data-show-bookmarks] .dve-bookmark-start::before {
	content: '[';
}
.dve-paper[data-show-bookmarks] .dve-bookmark-end::before {
	content: ']';
}
.dve-paper[data-show-bookmarks] .dve-bookmark-point::before {
	content: '\\2336';
	font-weight: normal;
}

/* Pictures: selection outline and proportional resize handle */
.dve-paper .dve-picture {
	position: relative;
	display: inline-block;
	max-width: 100%;
	line-height: 0;
}
.dve-paper .dve-picture-selected {
	outline: 2px solid var(--word);
	outline-offset: 1px;
}
.dve-picture-handle {
	position: absolute;
	right: -5px;
	bottom: -5px;
	display: none;
	width: 10px;
	height: 10px;
	border: 1px solid var(--word);
	background: #fff;
	cursor: nwse-resize;
}
.dve-picture-selected .dve-picture-handle {
	display: block;
}
.dve-dialog textarea {
	min-height: 60px;
	padding: 6px 8px;
	border: 1px solid var(--line);
	border-radius: var(--dve-radius, var(--office-radius, 4px));
	background: var(--surface);
	color: var(--ink);
	font: inherit;
	resize: vertical;
}
.dve-dialog-row {
	display: grid;
	grid-template-columns: 1fr 1fr;
	gap: 10px;
}
.dve-dialog .dve-dialog-check {
	display: flex;
	align-items: center;
	gap: 6px;
	color: var(--ink);
}

/* Header/footer editing (double-click a header or footer) */
.dve-header-footer-slot[data-slot] {
	cursor: text;
}
.dve-header-footer-editing {
	outline: 1px dashed var(--word);
	outline-offset: 4px;
}
.dve-header-footer-editor .ProseMirror {
	outline: none;
	white-space: pre-wrap;
}
.dve-header-footer-editor .ProseMirror p {
	margin: 0;
}

/* Section break marks after the paragraph that ends a section */
.dve-paper .dve-section-end::after {
	display: block;
	margin: 6px 0;
	border-top: 1px dotted var(--muted);
	border-bottom: 1px dotted var(--muted);
	color: var(--muted);
	content: attr(data-section-break);
	font-size: 10px;
	line-height: 14px;
	text-align: center;
	-webkit-user-select: none;
	user-select: none;
}

/* Floating pictures on the editing surface (picture-float-style.ts): at their anchor's position,
 * in front of or behind the text, on a line of their own, or floated with the text beside them. */
.dve-paper .ProseMirror,
.dve-header-footer-body {
	isolation: isolate;
}
.dve-paper :is(.dve-picture, .dve-shape).dve-float-absolute,
.dve-header-footer-body :is(.dve-picture, .dve-shape).dve-float-absolute {
	position: absolute;
	z-index: 2;
}
.dve-paper :is(.dve-picture, .dve-shape).dve-float-behind,
.dve-header-footer-body :is(.dve-picture, .dve-shape).dve-float-behind {
	z-index: -1;
}
.dve-paper :is(.dve-picture, .dve-shape).dve-float-line,
.dve-header-footer-body :is(.dve-picture, .dve-shape).dve-float-line {
	display: block;
	width: fit-content;
}
.dve-paper :is(.dve-picture, .dve-shape).dve-float-side-left,
.dve-header-footer-body :is(.dve-picture, .dve-shape).dve-float-side-left {
	float: left;
}
.dve-paper :is(.dve-picture, .dve-shape).dve-float-side-right,
.dve-header-footer-body :is(.dve-picture, .dve-shape).dve-float-side-right {
	float: right;
}
.dve-picture-frame {
	display: block;
	overflow: visible;
}

/* Floating pictures: an approximation of Word's text wrapping */
.dve-paper .dve-float-left,
.dve-header-footer-body .dve-float-left {
	float: left;
	margin: 2px 12px 6px 0;
}
.dve-paper .dve-float-right,
.dve-header-footer-body .dve-float-right {
	float: right;
	margin: 2px 0 6px 12px;
}
.dve-paper .dve-float-block {
	display: block;
	width: fit-content;
	margin: 6px 0;
}
.dve-paper .dve-float-block-center {
	margin-right: auto;
	margin-left: auto;
}
.dve-paper .dve-float-block-right {
	margin-left: auto;
}
.dve-paper[data-show-marks] .ProseMirror p::after,
.dve-paper[data-show-marks] .ProseMirror h1::after,
.dve-paper[data-show-marks] .ProseMirror h2::after,
.dve-paper[data-show-marks] .ProseMirror h3::after {
	color: var(--blue);
	content: '\\00b6';
	opacity: 0.7;
	pointer-events: none;
}

/* Font and Paragraph dialogs */
.dve-format-dialog {
	--office-dialog-width: min(520px, calc(100vw - 32px));
}
.dve-format-dialog .dve-dialog-fieldset {
	display: grid;
	gap: 8px;
	margin: 0;
	padding: 8px 10px 10px;
	border: 1px solid var(--line);
	border-radius: 6px;
}
.dve-format-dialog legend {
	padding: 0 4px;
	color: var(--muted);
	font-size: 12px;
}
.dve-format-dialog .dve-dialog-cols {
	grid-template-columns: repeat(var(--cols, 2), minmax(0, 1fr));
}
.dve-format-dialog input[type='color'] {
	padding: 2px;
}
/* A dialog colour: the colour input and the colour menu with the Theme Colors beside it. */
.dve-color-field {
	display: flex;
	gap: 4px;
	min-width: 0;
}
.dve-color-field input[type='color'] {
	flex: 1;
	min-width: 0;
}
.dve-color-field-menu {
	flex: none;
	min-width: 28px;
	padding: 0 6px;
	border: 1px solid var(--line);
	border-radius: var(--dve-radius, var(--office-radius, 4px));
	background: var(--surface);
	color: var(--ink);
	font: inherit;
	cursor: pointer;
}
.dve-color-field-menu:disabled {
	opacity: 0.5;
	cursor: default;
}
.dve-format-dialog .dve-dialog-fieldset > .dve-dialog-check {
	display: flex;
}
.dve-font-dialog .dve-dialog-fieldset:nth-of-type(1) {
	grid-template-columns: repeat(2, minmax(0, 1fr));
}
.dve-font-dialog .dve-font-tab-panel[hidden] {
	display: none;
}
.dve-font-tab-panel {
	display: grid;
	gap: 10px;
}
.dve-font-dialog .dve-font-tab-panel .dve-dialog-fieldset:has(.dve-dialog-cols) {
	grid-template-columns: 1fr;
}
.dve-font-tabs {
	display: flex;
	gap: 2px;
	border-bottom: 1px solid var(--line);
}
.dve-font-tabs button {
	background: transparent;
	border: 0;
	border-radius: 0;
	padding: 7px 14px;
}
.dve-font-tabs button[aria-selected='true'] {
	color: var(--word);
	border-bottom: 2px solid var(--word);
	font-weight: 600;
}
.dve-format-preview {
	display: grid;
	min-height: 54px;
	place-items: center;
	border: 1px solid var(--line);
	border-radius: var(--dve-radius, var(--office-radius, 4px));
	background: #fff;
	color: #000;
	overflow: hidden;
}
.dve-dialog input[type='checkbox'] {
	width: 16px;
	height: 16px;
	padding: 0;
	margin: 0;
	accent-color: var(--word);
}
.dve-format-dialog .dve-dialog-fieldset:has(> .dve-dialog-check):not(:has(> .dve-dialog-cols)) {
	grid-template-columns: repeat(2, minmax(0, 1fr));
	gap: 6px 12px;
}
.dve-format-dialog
	.dve-dialog-fieldset:has(> .dve-dialog-check):not(:has(> .dve-dialog-cols))
	legend {
	grid-column: 1 / -1;
}

/* View > Gridlines: a quarter-inch alignment grid over the page. */
.dve-paper[data-show-gridlines] {
	background-image:
		linear-gradient(to right, #8ab4f855 1px, transparent 1px),
		linear-gradient(to bottom, #8ab4f855 1px, transparent 1px);
	background-size: 24px 24px;
}

.dve-dialog-message {
	min-height: 1.2em;
	margin: 0;
	color: #b3261e;
	font-size: 12px;
}

/* View > Ruler: placement only; the shared office-ui-ruler draws ticks, margins and markers. */
.dve-canvas > .dve-ruler {
	position: sticky;
	top: -30px;
	z-index: 6;
	flex: none;
	height: 22px;
	margin: -30px auto 8px;
	border: 1px solid var(--line);
	pointer-events: none;
}

/* Forced colours: selected, current and pressed states keep a system highlight. */
@media (forced-colors: active) {
	.dve-font-tabs button[aria-selected='true'] {
		forced-color-adjust: none;
		border-color: Highlight;
		background: Highlight;
		color: HighlightText;
	}
}

.dve-paper td:is([data-text-direction='tbRl'], [data-text-direction='rl']) {
	writing-mode: vertical-rl;
}

.dve-paper td[data-text-direction='btLr'] {
	writing-mode: vertical-lr;
}
.dve-paper td[data-text-direction='btLr'] > p {
	rotate: 180deg;
}

.dve-picture > :is(img, svg) {
	transform: var(--dve-picture-transform, none);
}
`;

// raw-css:src/docx/styles/selection-pane.css?raw
var selection_pane_default = `.dve-selection-pane:not([hidden]) {
	display: flex;
	flex: 0 0 min(17rem, 38%);
	flex-direction: column;
	min-width: 0;
	box-sizing: border-box;
	padding: 10px;
	border-inline-start: var(--office-border-width) solid var(--office-border);
	background: var(--office-surface);
	color: var(--office-foreground, var(--ink));
}

.dve-selection-pane header {
	display: flex;
	justify-content: space-between;
	align-items: center;
	gap: 8px;
	flex: none;
}

.dve-selection-pane h2 {
	margin: 0;
	font-size: 1rem;
}

.dve-selection-pane ul {
	margin: 8px 0 0;
	padding: 0;
	list-style: none;
	overflow: auto;
}

.dve-selection-pane :is(button, input) {
	box-sizing: border-box;
	min-height: 28px;
	border: 1px solid transparent;
	border-radius: var(--office-radius);
	background: transparent;
	font: inherit;
	color: inherit;
}

.dve-selection-pane button {
	cursor: pointer;
}

.dve-selection-pane header button {
	min-width: 28px;
}

.dve-selection-pane li > :is(button, input) {
	width: 100%;
	padding: 4px 6px;
	text-align: start;
}

.dve-selection-pane li > button {
	overflow: hidden;
	text-overflow: ellipsis;
	white-space: nowrap;
}

.dve-selection-pane button:hover {
	background: var(--office-selected, var(--accent-soft));
}

.dve-selection-pane button[aria-pressed='true'] {
	background: var(--office-selected, var(--accent-soft));
}

.dve-selection-pane :is(button, input):focus-visible {
	outline: var(--office-focus-width) solid var(--office-ring);
	outline-offset: -2px;
}

@media (forced-colors: active) {
	.dve-selection-pane button[aria-pressed='true'] {
		forced-color-adjust: none;
		border-color: CanvasText;
		background: Highlight;
		color: HighlightText;
	}
}
`;

// raw-css:src/docx/styles/page-navigator.css?raw
var page_navigator_default = `/* Page thumbnail rail and ribbon customisation */
[data-dve-hidden] {
	display: none !important;
}
.dve-pages-rail {
	display: flex;
	flex: none;
	flex-direction: column;
	box-sizing: border-box;
	width: min(156px, 25%);
	container: page-thumbnails / inline-size;
	min-height: 0;
	border-right: 1px solid var(--line);
	background: var(--surface);
	color: var(--ink);
}
.dve-pages-rail[hidden] {
	display: none;
}
.dve-pages-head {
	display: flex;
	align-items: center;
	justify-content: space-between;
	padding: 6px 8px;
	border-bottom: 1px solid var(--line);
	font-size: 11px;
	font-weight: 600;
}
.dve-pages-head > span {
	overflow: hidden;
	text-overflow: ellipsis;
	white-space: nowrap;
}
.dve-pages-close {
	border: 0;
	border-radius: var(--dve-radius, var(--office-radius, 4px));
	background: none;
	color: var(--muted);
	font-size: 16px;
	line-height: 1;
	cursor: pointer;
}
.dve-pages-close:hover {
	background: var(--word-soft);
}
.dve-pages-message {
	overflow: auto;
	overflow-wrap: anywhere;
	margin: 0;
	padding: 12px 10px;
	color: var(--muted);
	font-size: 11px;
	line-height: 1.4;
}
.dve-pages-message[hidden],
.dve-pages-list[hidden] {
	display: none;
}
.dve-pages-list {
	position: relative;
	flex: 1;
	min-height: 0;
	overflow-y: auto;
	scrollbar-width: thin;
	padding: 10px 0 16px;
	display: flex;
	flex-direction: column;
	align-items: center;
	gap: 10px;
}
.dve-page-thumb {
	display: flex;
	flex: none;
	flex-direction: column;
	align-items: center;
	gap: 3px;
	padding: 4px;
	border: 2px solid transparent;
	border-radius: var(--dve-radius, var(--office-radius, 4px));
	cursor: pointer;
}
.dve-page-thumb:hover {
	background: var(--word-soft);
}
.dve-page-thumb[aria-selected='true'] {
	border-color: var(--word);
	background: var(--word-soft);
}
.dve-page-thumb-sheet {
	position: relative;
	overflow: hidden;
	background: #fff;
	box-shadow: 0 1px 3px #20212440;
	pointer-events: none;
}
.dve-page-thumb-sheet .dve-print-page {
	position: absolute;
	top: 0;
	left: 0;
	box-shadow: none;
}
.dve-page-thumb-number {
	color: var(--muted);
	font-size: 11px;
}
.dve-page-thumb[aria-selected='true'] .dve-page-thumb-number {
	color: var(--ink);
	font-weight: 600;
}
@container page-thumbnails (width < 144px) {
	.dve-page-thumb {
		padding: 2px;
	}
	.dve-page-thumb-sheet {
		zoom: 0.4;
	}
}
@container page-thumbnails (100px <= width < 144px) {
	.dve-page-thumb-sheet {
		zoom: 0.65;
	}
}
@media print {
	.dve-pages-rail {
		display: none !important;
	}
}

/* Forced colours: selected, current and pressed states keep a system highlight. */
@media (forced-colors: active) {
	.dve-page-thumb[aria-selected='true'],
	.dve-page-thumb[aria-selected='true'] .dve-page-thumb-number {
		forced-color-adjust: none;
		border-color: Highlight;
		background: Highlight;
		color: HighlightText;
	}
}
`;

// raw-css:src/docx/styles/keyboard-menu.css?raw
var keyboard_menu_default = `/* Keyboard shortcut help. The context menu is the shared office-ui-context-menu element. */
.dve-shortcut-help {
	max-height: calc(100% - 180px);
	overflow: auto;
	width: min(560px, calc(100% - 32px));
}
.dve-shortcut-help .dve-shortcut-note {
	margin: 0;
	color: var(--muted);
	font-size: 12px;
}
.dve-shortcut-help table {
	width: 100%;
	border-collapse: collapse;
}
.dve-shortcut-help th,
.dve-shortcut-help td {
	padding: 5px 8px;
	border-bottom: 1px solid var(--dve-border, var(--office-border, #d1d5db));
	text-align: left;
	vertical-align: top;
}
.dve-shortcut-help th {
	color: var(--muted);
	font-size: 12px;
	font-weight: 600;
}
.dve-shortcut-help kbd {
	padding: 1px 6px;
	border: 1px solid var(--dve-border, var(--office-border, #d1d5db));
	border-radius: var(--dve-radius, var(--office-radius, 4px));
	background: var(--surface);
	font:
		12px/1.4 ui-monospace,
		'SFMono-Regular',
		Consolas,
		monospace;
	white-space: nowrap;
}
.dve-canvas:focus-visible {
	outline-offset: -2px;
}

/* Command-level KeyTips sit on the control itself, fixed to the viewport. */
.dve-keytip-command {
	position: fixed;
	bottom: auto;
}
.dve-keytip[hidden] {
	display: none;
}
`;

// raw-css:src/docx/styles/smartart.css?raw
var smartart_default = `/* SmartArt: a read-only display of the diagram's saved drawing */
.dve-smartart {
	position: relative;
	max-width: 100%;
	box-sizing: border-box;
	vertical-align: bottom;
	line-height: normal;
}
.dve-smartart:not(.dve-float-left):not(.dve-float-right):not(.dve-float-block) {
	display: inline-block;
}
.dve-smartart:focus-visible {
	outline: 2px solid var(--word);
	outline-offset: 2px;
}
.dve-smartart-selected {
	outline: 2px solid var(--word);
	outline-offset: 1px;
}
.dve-smartart-drawing {
	display: block;
	width: 100%;
	height: 100%;
}
.dve-smartart-box {
	overflow: auto;
	border: 1px dashed var(--line);
	background: var(--canvas);
	color: var(--text, #1f1f1f);
	font-size: 12px;
}
.dve-smartart-placeholder {
	display: block;
	padding: 6px 8px;
}
.dve-smartart-heading {
	display: block;
	color: var(--muted);
	font-size: 11px;
}
.dve-smartart-placeholder ul,
.dve-smartart-notes ul {
	margin: 4px 0 0;
	padding-left: 18px;
}
.dve-smartart-info {
	position: absolute;
	top: 2px;
	right: 2px;
	display: none;
	width: 20px;
	height: 20px;
	padding: 0;
	border: 1px solid var(--line);
	border-radius: 50%;
	background: var(--surface, #fff);
	color: var(--muted);
	font: italic 700 12px/1 serif;
	cursor: pointer;
}
.dve-smartart:hover .dve-smartart-info,
.dve-smartart:focus-within .dve-smartart-info,
.dve-smartart-selected .dve-smartart-info,
.dve-smartart-info[aria-expanded='true'] {
	display: block;
}
.dve-smartart-notes {
	position: absolute;
	z-index: 3;
	top: 26px;
	right: 2px;
	width: max-content;
	max-width: min(320px, 90%);
	padding: 6px 8px;
	border: 1px solid var(--line);
	border-radius: var(--dve-radius, var(--office-radius, 4px));
	background: var(--surface, #fff);
	color: var(--text, #1f1f1f);
	font-size: 11px;
	text-align: left;
	box-shadow: 0 2px 8px rgb(0 0 0 / 0.18);
}
.dve-smartart-notes[hidden] {
	display: none;
}
/* The SmartArt text pane docks beside the page while a SmartArt is selected and the pane is open. */
.dve-smartart-text-pane {
	flex: none;
	align-self: flex-start;
	width: 260px;
	max-width: 40%;
	margin: 12px 12px 0 0;
}
.dve-smartart-text-pane[hidden] {
	display: none;
}
.dve-smartart-dialog .dve-smartart-picker {
	display: grid;
	width: min(760px, 86vw);
}
`;

// raw-css:src/docx/styles/content-controls.css?raw
var content_controls_default = `/* Content controls (w:sdt): Word's hover and selected outline, title tab and grey placeholder. */
.dve-sdt {
	position: relative;
	box-decoration-break: clone;
	-webkit-box-decoration-break: clone;
}
.dve-sdt-tag {
	/* Word's tag colours (its PDF export) behind the theme's tokens. */
	--dve-sdt-tag-fill: var(--office-selected, #ecf2f7);
	--dve-sdt-tag-stroke: var(--office-border, #a0bed7);
	--dve-sdt-tag-middle: calc(100% - 4.56pt);
	position: relative;
	display: inline-block;
	box-sizing: border-box;
	/* The straight middle of the outline; the arc-sided ends are SVG (content-control-tag-shape.ts). */
	background:
		linear-gradient(var(--dve-sdt-tag-stroke), var(--dve-sdt-tag-stroke)) center top /
			var(--dve-sdt-tag-middle) 1.08pt no-repeat,
		linear-gradient(var(--dve-sdt-tag-stroke), var(--dve-sdt-tag-stroke)) center bottom /
			var(--dve-sdt-tag-middle) 1.08pt no-repeat,
		linear-gradient(var(--dve-sdt-tag-fill), var(--dve-sdt-tag-fill)) center /
			var(--dve-sdt-tag-middle) 100% no-repeat;
	color: var(--office-foreground, #000000);
	font-style: normal;
	font-weight: normal;
	text-align: start;
	white-space: nowrap;
	user-select: none;
}
.dve-sdt-tag:not([data-inline-tag]) {
	--dve-sdt-tag-fill: var(--office-surface, #fcfcfc);
}
.dve-sdt-tag::before {
	content: attr(data-tag-title);
}
/* An inline end tag has no title: a zero-width character gives it a text baseline like the start tag's,
   so both ends sit at the same height (an empty inline-block rests on its bottom margin edge). */
.dve-sdt-tag[data-tag-edge='end'][data-inline-tag]::before {
	content: '\\200b';
}
.dve-sdt-tag-end {
	position: absolute;
	top: 0;
	width: 2.28pt;
	height: 100%;
	pointer-events: none;
}
.dve-sdt-tag-end[data-side='left'] {
	left: 0;
}
.dve-sdt-tag-end[data-side='right'] {
	right: 0;
}
/* A right-to-left paragraph puts the opening tag on the right: mirror its ends and marker. */
.dve-sdt-tag[data-tag-direction='rtl'] .dve-sdt-tag-end {
	transform: scaleX(-1);
}
.dve-sdt-tag[data-tag-direction='rtl'] .dve-sdt-tag-end[data-side='left'] {
	right: 0;
	left: auto;
}
.dve-sdt-tag[data-tag-direction='rtl'] .dve-sdt-tag-end[data-side='right'] {
	right: auto;
	left: 0;
}
.dve-sdt-tag-fill {
	fill: var(--dve-sdt-tag-fill);
}
.dve-sdt-tag-line {
	fill: none;
	stroke: var(--dve-sdt-tag-stroke);
	stroke-width: 1.08;
	stroke-linejoin: round;
}
.dve-sdt-tag-marker {
	fill: var(--dve-sdt-tag-stroke);
	stroke: var(--dve-sdt-tag-stroke);
	stroke-width: 0.14;
}
.dve-sdt[data-sdt-placeholder],
p[data-sdt-block] .dve-sdt[data-sdt-placeholder],
td[data-sdt-cell][data-sdt-placeholder] {
	color: #808080;
}
.dve-sdt:hover,
.dve-sdt.dve-sdt-active,
p[data-sdt-block]:hover,
p[data-sdt-block].dve-sdt-active,
td[data-sdt-cell]:hover,
td[data-sdt-cell].dve-sdt-active {
	outline: 1px solid var(--dve-sdt-outline, #b6b6b6);
	outline-offset: 1px;
}
/* A control around a table cell outlines the cell inside its borders. */
td[data-sdt-cell] {
	position: relative;
}
td[data-sdt-cell]:hover,
td[data-sdt-cell].dve-sdt-active {
	outline-offset: -2px;
}
.dve-sdt.dve-sdt-active,
p[data-sdt-block].dve-sdt-active,
td[data-sdt-cell].dve-sdt-active {
	outline-color: var(--dve-sdt-active, #4472c4);
}
/* The title tab sits above the control while it is hovered or holds the caret. */
.dve-sdt[data-sdt-title]:hover::before,
.dve-sdt[data-sdt-title].dve-sdt-active::before,
p[data-sdt-block][data-sdt-title]:hover::before,
p[data-sdt-block][data-sdt-title].dve-sdt-active::before,
td[data-sdt-cell][data-sdt-title]:hover::before,
td[data-sdt-cell][data-sdt-title].dve-sdt-active::before {
	content: attr(data-sdt-title);
	position: absolute;
	left: -1px;
	bottom: 100%;
	max-width: 22em;
	padding: 0 6px;
	overflow: hidden;
	background: var(--dve-sdt-active, #4472c4);
	color: #fff;
	font: 11px/16px var(--office-font, system-ui, sans-serif);
	text-overflow: ellipsis;
	white-space: nowrap;
	pointer-events: none;
	z-index: 2;
}
p[data-sdt-block] {
	position: relative;
}
p[data-sdt-block][data-sdt-title]:hover::before,
p[data-sdt-block][data-sdt-title].dve-sdt-active::before,
td[data-sdt-cell][data-sdt-title]:hover::before,
td[data-sdt-cell][data-sdt-title].dve-sdt-active::before {
	bottom: auto;
	top: -17px;
}
/* A drop-down, combo box or date picker shows its arrow at the end. */
.dve-sdt[data-sdt-kind='dropDownList'].dve-sdt-active::after,
.dve-sdt[data-sdt-kind='comboBox'].dve-sdt-active::after,
.dve-sdt[data-sdt-kind='date'].dve-sdt-active::after,
.dve-sdt[data-sdt-kind='dropDownList']:hover::after,
.dve-sdt[data-sdt-kind='comboBox']:hover::after,
.dve-sdt[data-sdt-kind='date']:hover::after {
	content: '\\25be';
	display: inline-block;
	width: 16px;
	margin-left: 4px;
	background: var(--dve-sdt-active, #4472c4);
	color: #fff;
	font-size: 11px;
	line-height: 16px;
	text-align: center;
	vertical-align: baseline;
	cursor: pointer;
}
.dve-sdt[data-sdt-kind='date']:hover::after,
.dve-sdt[data-sdt-kind='date'].dve-sdt-active::after {
	content: '\\25bc';
	font-size: 8px;
}
.dve-sdt[data-sdt-kind='checkbox'],
td[data-sdt-cell][data-sdt-kind='checkbox'],
td[data-sdt-cell][data-sdt-kind='dropDownList'] {
	cursor: pointer;
}
/* A drop-down or date cell shows its arrow at the cell's top right corner. */
td[data-sdt-cell][data-sdt-kind='dropDownList']:is(:hover, .dve-sdt-active)::after,
td[data-sdt-cell][data-sdt-kind='comboBox']:is(:hover, .dve-sdt-active)::after,
td[data-sdt-cell][data-sdt-kind='date']:is(:hover, .dve-sdt-active)::after {
	content: '\\25be';
	position: absolute;
	top: 2px;
	right: 2px;
	width: 16px;
	background: var(--dve-sdt-active, #4472c4);
	color: #fff;
	font-size: 11px;
	line-height: 16px;
	text-align: center;
	pointer-events: none;
}
.dve-sdt[data-sdt-lock='sdtLocked']:hover,
.dve-sdt[data-sdt-lock='sdtContentLocked']:hover {
	outline-style: solid;
}

/* The calendar and list popups of drop-down, combo box and date controls. */
.ribbon-popover.sdt-calendar {
	display: grid;
	gap: 6px;
	width: 224px;
	padding: 8px;
}
.sdt-calendar-head {
	display: flex;
	align-items: center;
	justify-content: space-between;
	color: var(--ink);
	font: 600 13px var(--office-font, system-ui, sans-serif);
}
.sdt-calendar-head button,
.sdt-calendar-foot button {
	min-width: 26px;
	height: 24px;
	border: 1px solid transparent;
	background: transparent;
	color: var(--ink);
	font: inherit;
	cursor: pointer;
}
.sdt-calendar-head button:hover,
.sdt-calendar-foot button:hover {
	background: var(--accent-soft);
}
.sdt-calendar-grid {
	display: grid;
	grid-template-columns: repeat(7, 1fr);
	gap: 1px;
	text-align: center;
}
.sdt-calendar-grid span,
.sdt-calendar-grid button {
	height: 26px;
	border: 1px solid transparent;
	background: transparent;
	color: var(--ink);
	font: 12px var(--office-font, system-ui, sans-serif);
	line-height: 24px;
}
.sdt-calendar-grid span {
	color: var(--muted);
}
.sdt-calendar-grid button {
	cursor: pointer;
}
.sdt-calendar-grid button:hover,
.sdt-calendar-grid button:focus-visible {
	background: var(--accent-soft);
}
.sdt-calendar-grid button.outside {
	color: var(--muted);
}
.sdt-calendar-grid button.today {
	border-color: var(--blue);
}
.sdt-calendar-grid button.selected {
	background: var(--blue);
	color: #fff;
}
.sdt-calendar-foot {
	display: flex;
	justify-content: center;
}

/* Insert > Equation dialog: the LaTeX source and the live preview. */
.dve-equation-source {
	width: 100%;
	box-sizing: border-box;
	font:
		13px/1.4 Consolas,
		'Cascadia Mono',
		monospace;
}
.dve-equation-preview {
	display: flex;
	align-items: center;
	justify-content: center;
	min-height: 64px;
	padding: 8px;
	overflow: auto;
	border: 1px solid var(--line);
	background: var(--surface);
	color: var(--ink);
	font-size: 20px;
}

/* Legacy form fields: Word shades a text field's result, and draws a check box or a drop-down's
   entry from the field's data on its (otherwise hidden) begin marker. */
.ProseMirror:not([data-form-shading='off']) span[data-field='FORMTEXT'],
.ProseMirror:not([data-form-shading='off']) .dve-form-field {
	background-color: var(--dve-form-field-shading, #d9d9d9);
}
.dve-field-marker.dve-form-field {
	font-size: inherit;
	cursor: default;
}

/* Restrict Editing: the regions the document lets the current user edit, highlighted as Word does. */
.ProseMirror .dve-editable-region {
	background-color: var(--dve-editable-region, rgba(255, 213, 79, 0.35));
	box-shadow: inset 0 -1px 0 rgba(191, 144, 0, 0.55);
}

/* Forced colours: selected, current and pressed states keep a system highlight. */
@media (forced-colors: active) {
	/* The control holding the caret: a system highlight outline, title tab and arrow. */
	.dve-sdt.dve-sdt-active,
	p[data-sdt-block].dve-sdt-active,
	td[data-sdt-cell].dve-sdt-active {
		outline-color: Highlight !important;
	}
	.dve-sdt-active::before,
	.dve-sdt-active::after {
		forced-color-adjust: none;
		background: Highlight !important;
		color: HighlightText !important;
	}
	.sdt-calendar-grid button.selected {
		forced-color-adjust: none;
		border-color: Highlight;
		background: Highlight;
		color: HighlightText;
	}
}
`;

// raw-css:src/docx/styles/shapes.css?raw
var shapes_default = `/* Drawing shapes on the editing surface, the draw tool and the Insert > Shapes gallery. */
.ProseMirror p {
	position: relative;
}
.dve-shape,
.dve-ink {
	display: inline-block;
	position: relative;
	vertical-align: bottom;
	line-height: 0;
}
.dve-shape svg,
.dve-ink svg {
	display: block;
}
/* A text box's own paragraphs over its shape (editing surface, story previews and Print Layout),
 * inset by its body properties and clipped to the shape. */
.dve-text-box-content {
	position: absolute;
	inset: 0;
	box-sizing: border-box;
	display: flex;
	flex-direction: column;
	overflow: hidden;
	line-height: normal;
	font-size: 11pt;
	text-align: left;
	white-space: normal;
	pointer-events: none;
}
.dve-text-box-content p {
	margin: 0;
	flex: none;
}
/* \`vert\`: lines run down, the first at the right; \`vert270\` is that turned half a turn. */
.dve-text-box-vertical,
.dve-text-box-upward {
	writing-mode: vertical-rl;
}
.dve-text-box-upward {
	transform: rotate(180deg);
}
/* \`wrap="none"\`: lines break only where the paragraphs do. Paragraphs set their own white-space. */
.dve-text-box-nowrap,
.dve-text-box-nowrap * {
	text-wrap-mode: nowrap;
}
.dve-text-box-content table {
	border-collapse: collapse;
	flex: none;
}
.dve-shape-floating,
.dve-ink-floating {
	position: absolute;
	z-index: 2;
}
.dve-shape-floating.dve-shape-behind {
	z-index: 0;
}
.dve-shape-selected,
.dve-ink-selected,
.dve-paper .dve-drawing-secondary {
	outline: 2px solid var(--blue, #2b579a);
	outline-offset: 2px;
}
.dve-shape-handle {
	display: none;
	position: absolute;
	right: -6px;
	bottom: -6px;
	width: 9px;
	height: 9px;
	border: 1px solid var(--blue, #2b579a);
	background: #fff;
	cursor: nwse-resize;
}
.dve-shape-selected .dve-shape-handle {
	display: block;
}
.dve-drawing-shape,
.dve-drawing-shape * {
	cursor: crosshair !important;
}
.dve-shape-rubber {
	position: fixed;
	z-index: 1000;
	border: 1px dashed var(--blue, #2b579a);
	background: rgba(68, 114, 196, 0.12);
	pointer-events: none;
}

.ribbon-popover.shape-picker {
	width: 244px;
	max-height: 420px;
	padding: 6px 8px 8px;
	overflow-y: auto;
}
.shape-picker h4 {
	margin: 6px 0 4px;
	color: var(--muted);
	font: 600 11px var(--office-font, system-ui, sans-serif);
}
.shape-picker-grid {
	display: grid;
	grid-template-columns: repeat(8, 26px);
	gap: 2px;
}
.shape-picker-grid button {
	display: flex;
	align-items: center;
	justify-content: center;
	width: 26px;
	height: 26px;
	padding: 0;
	border: 1px solid transparent;
	background: transparent;
	cursor: pointer;
}
.shape-picker-grid button:hover,
.shape-picker-grid button:focus-visible {
	border-color: var(--blue, #2b579a);
	background: var(--accent-soft);
}
.dve-ink svg {
	overflow: visible;
}
/* One member of a selected drawing group, picked by a click inside it. */
.dve-group-member {
	position: absolute;
	box-sizing: border-box;
	border: 1px dashed var(--blue, #2b579a);
	cursor: move;
	z-index: 1;
}
.dve-group-member[hidden] {
	display: none;
}
.dve-group-member-handle {
	position: absolute;
	right: -5px;
	bottom: -5px;
	width: 7px;
	height: 7px;
	border: 1px solid var(--blue, #2b579a);
	background: #fff;
	cursor: nwse-resize;
}
`;

// raw-css:src/docx/styles/paste-options.css?raw
var paste_options_default = `/* The Paste Options button Word shows after a paste; its menu is office-ui-context-menu. */
.dve-paste-options {
	position: fixed;
	z-index: 40;
	display: inline-flex;
	align-items: center;
	justify-content: center;
	width: 26px;
	height: 22px;
	padding: 0;
	border: 1px solid var(--line);
	border-radius: var(--dve-radius, var(--office-radius, 4px));
	background: var(--surface);
	color: inherit;
	box-shadow: 0 1px 3px rgb(0 0 0 / 0.2);
	cursor: pointer;
}
.dve-paste-options:hover,
.dve-paste-options:focus-visible {
	border-color: var(--word);
}
.dve-paste-special select {
	width: 100%;
	min-width: 240px;
}
.dve-paste-special-note {
	max-width: 360px;
	margin: 0;
}
`;

// raw-css:src/docx/styles/pdf-options.css?raw
var pdf_options_default = `/* File > Export > Create a PDF: the Options step, one choice per line as in Word. */
.dve-format-dialog.dve-pdf-options-dialog
	.dve-dialog-fieldset:has(> .dve-dialog-check):not(:has(> .dve-dialog-cols)) {
	grid-template-columns: minmax(0, 1fr);
	gap: 6px;
}
.dve-pdf-options-dialog input[type='radio'] {
	width: 16px;
	height: 16px;
	padding: 0;
	margin: 0;
	accent-color: var(--word);
}
.dve-pdf-options-dialog .dve-pdf-pages {
	grid-template-columns: auto repeat(2, minmax(0, 1fr));
	align-items: end;
}
.dve-pdf-options-dialog .dve-pdf-pages input[type='number'] {
	min-width: 0;
}
.dve-pdf-options-dialog input[aria-invalid='true'] {
	border-color: var(--office-danger, #b3261e);
}
.dve-pdf-options-dialog .dve-pdf-balloons {
	padding-inline-start: 22px;
}
.dve-pdf-options-dialog .dve-pdf-bookmark-sources {
	display: grid;
	gap: 6px;
	padding-inline-start: 22px;
}
.dve-pdf-options-dialog .dve-dialog-check:has(input:disabled) {
	opacity: 0.6;
}
`;

// raw-css:src/docx/styles/picture-crop.css?raw
var picture_crop_default = `/* Picture Format > Crop: the crop frame with Word's black handles over the faded whole picture. */
.dve-crop-overlay {
	position: fixed;
	z-index: 40;
	box-sizing: border-box;
	outline: 1px solid #000;
	cursor: move;
	touch-action: none;
}
.dve-crop-ghost,
.dve-crop-shown {
	position: absolute;
	background: center / 100% 100% no-repeat;
}
.dve-crop-ghost {
	opacity: 0.4;
}
.dve-crop-window {
	position: absolute;
	inset: 0;
	overflow: hidden;
	background: var(--paper, #fff);
}
.dve-crop-handle {
	position: absolute;
	box-sizing: border-box;
	border: 1px solid #fff;
	background: #000;
}
.dve-crop-lt,
.dve-crop-rt,
.dve-crop-rb,
.dve-crop-lb {
	width: 14px;
	height: 14px;
}
.dve-crop-lt {
	left: -3px;
	top: -3px;
	cursor: nwse-resize;
}
.dve-crop-rt {
	right: -3px;
	top: -3px;
	cursor: nesw-resize;
}
.dve-crop-rb {
	right: -3px;
	bottom: -3px;
	cursor: nwse-resize;
}
.dve-crop-lb {
	left: -3px;
	bottom: -3px;
	cursor: nesw-resize;
}
.dve-crop-t,
.dve-crop-b {
	left: calc(50% - 9px);
	width: 18px;
	height: 6px;
	cursor: ns-resize;
}
.dve-crop-t {
	top: -3px;
}
.dve-crop-b {
	bottom: -3px;
}
.dve-crop-l,
.dve-crop-r {
	top: calc(50% - 9px);
	width: 6px;
	height: 18px;
	cursor: ew-resize;
}
.dve-crop-l {
	left: -3px;
}
.dve-crop-r {
	right: -3px;
}
`;

// src/docx/styles/index.ts
var themeTokenText = legacyThemeAliases(":host", "--dve-", "--_dve-") + ":host{color-scheme:var(--office-color-scheme, light);}", editorStyleText = [
  themeTokenText,
  aliases_default,
  // Private aliases resolve on the host; legacy compatibility only remaps the inner chrome.
  legacyThemeBridge(".dve-frame", "--_dve-"),
  base_default,
  ribbon_default,
  ribbon_buttons_default,
  ribbon_gallery_default,
  ribbon_widgets_default,
  ribbon_styles_group_default,
  ribbon_popups_default,
  ribbon_polish_default,
  ribbon_home_menus_default,
  document_default,
  underline_default,
  print_default,
  chrome_titlebar_default,
  backstage_default,
  status_dialogs_default,
  document_inspector_default,
  chrome_document_default,
  selection_pane_default,
  page_navigator_default,
  keyboard_menu_default,
  smartart_default,
  picture_crop_default,
  content_controls_default,
  shapes_default,
  paste_options_default,
  pdf_options_default
].join(`
`);
var docs = /* @__PURE__ */ new WeakMap();
function editableBlocks(story) {
  return story.kind === "footnote" || story.kind === "endnote" ? withoutMark([...story.blocks]).editable : story.kind === "header" || story.kind === "footer" ? [...story.blocks] : [];
}
function storyDoc(story) {
  let cached = docs.get(story.blocks);
  if (cached) return cached;
  let doc = modelToDoc({ ...createDocument(), blocks: editableBlocks(story) });
  return docs.set(story.blocks, doc), doc;
}
function textBoxLines(value) {
  if (typeof value != "string") return [];
  try {
    let parsed = JSON.parse(value);
    return Array.isArray(parsed) ? parsed.map(String) : [];
  } catch {
    return [];
  }
}
function linesDoc(lines) {
  let paragraph2 = schema.nodes.paragraph;
  return schema.node(
    "doc",
    null,
    (lines.length ? lines : [""]).map(
      (line) => paragraph2.create(null, line ? schema.text(line) : null)
    )
  );
}
function textBoxUnits(doc, owner) {
  let story = owner?.story ?? { kind: "textBoxes" }, units = [];
  return doc.descendants((node, pos) => node.type.name !== "image" || typeof node.attrs.textBoxText != "string" ? true : (units.push({
    story,
    key: owner ? `${owner.key}/textBox:${pos}` : `textBox:${pos}`,
    group: findStoryGroup(story),
    scope: findStoryScope(story),
    doc: linesDoc(textBoxLines(node.attrs.textBoxText)),
    textBoxPos: pos,
    ...owner ? { ownerKey: owner.key, ownerDoc: doc } : {},
    replaceable: !!node.attrs.textBoxEditable
  }), false)), units;
}
function mainUnits(body) {
  return [{ story: { kind: "main" }, key: "main", group: "main", scope: "main", doc: body, replaceable: true }];
}
function searchUnits(body, model, open2, scope = "all") {
  let comments = new Map((model.comments ?? []).map((comment) => [comment.id, comment])), units = findStories(model).flatMap((story) => {
    if (story.kind === "main") return mainUnits(body);
    if (story.kind === "textBoxes") return textBoxUnits(body);
    let key3 = findStoryKey(story), group = findStoryGroup(story), unitScope = findStoryScope(story);
    if (story.kind === "comment") {
      let comment = comments.get(story.id);
      return [
        {
          story,
          key: key3,
          group,
          scope: unitScope,
          doc: linesDoc(story.text.split(`
`)),
          replaceable: !comment?.textReadOnly && !comment?.contentXml
        }
      ];
    }
    let doc = open2?.key === key3 ? open2.doc : storyDoc(story);
    return [
      { story, key: key3, group, scope: unitScope, doc, replaceable: true },
      ...textBoxUnits(doc, { story, key: key3 })
    ];
  });
  return scope === "all" ? units : units.filter((unit) => unit.scope === scope);
}
function findUnitMatches(units, query, options) {
  return units.flatMap(
    (unit, order) => findDocumentMatches(unit.doc, query, options).map((match) => ({ ...match, unit, order }))
  );
}
function replacedLines(unit, targets) {
  let doc = replaceTargets(EditorState.create({ doc: unit.doc }), targets).doc, lines = [];
  return doc.forEach((paragraph2) => lines.push(paragraph2.textContent)), lines;
}
function rewriteTextBox(tr, box) {
  let { unit } = box;
  if (unit.textBoxPos === void 0 || !unit.replaceable) return false;
  let pos = tr.mapping.map(unit.textBoxPos, 1), node = tr.doc.nodeAt(pos);
  if (node?.type.name !== "image" || typeof node.attrs.textBoxText != "string") return false;
  let lines = replacedLines(unit, box.targets);
  return tr.setNodeMarkup(pos, void 0, {
    ...node.attrs,
    textBoxText: JSON.stringify(lines),
    ...textBoxDrawingAttrs(lines, node.attrs.textBoxBorder !== false, node.attrs)
  }), true;
}
function replacedStoryBlocks(unit, targets, boxes, replaceFormat) {
  let { story } = unit, original = editableBlocks(story), tr = replaceTargets(EditorState.create({ doc: unit.doc }), targets, replaceFormat), count = targets.length;
  for (let box of boxes) rewriteTextBox(tr, box) && (count += box.targets.length);
  let blocks = docToModel(tr.doc, { ...createDocument(), blocks: original }).blocks;
  return story.kind !== "footnote" && story.kind !== "endnote" ? { blocks, count } : { blocks: withMark(blocks, withoutMark([...story.blocks]).mark), count };
}
function byUnit(entries) {
  let units = /* @__PURE__ */ new Map();
  for (let entry of entries) {
    let list = units.get(entry.match.unit) ?? [];
    list.push(entry.target), units.set(entry.match.unit, list);
  }
  return units;
}
function replaceInView(view, text, boxes, replaceFormat) {
  let transaction = replaceTargets(
    view.state,
    text.map((entry) => entry.target),
    replaceFormat
  ), count = text.length;
  for (let [unit, targets] of byUnit(boxes))
    rewriteTextBox(transaction, { unit, targets }) && (count += targets.length);
  let first = text[0]?.match;
  if (first) {
    let cursor = transaction.mapping.map(first.to, 1);
    transaction.setSelection(TextSelection.near(transaction.doc.resolve(cursor))).scrollIntoView();
  }
  return transaction.docChanged && view.dispatch(closeHistory(transaction)), count;
}
function writeStories(tr, model, entries, replaceFormat) {
  let stories = /* @__PURE__ */ new Map();
  for (let entry of entries) {
    let { unit } = entry.match, key3 = unit.ownerKey ?? unit.key, story = stories.get(key3) ?? { text: [], boxes: [] };
    unit.ownerKey ? story.boxes.push(entry) : (story.unit = unit, story.text.push(entry)), stories.set(key3, story);
  }
  let count = 0, notes = { footnote: /* @__PURE__ */ new Map(), endnote: /* @__PURE__ */ new Map() };
  for (let { unit: own, text, boxes } of stories.values()) {
    let unit = own ?? ownerUnit(expectDefined(boxes[0], "text box match").match.unit), { story } = unit, replaced = replacedStoryBlocks(
      unit,
      text.map((entry) => entry.target),
      [...byUnit(boxes)].map(([box, targets]) => ({ unit: box, targets })),
      replaceFormat
    );
    replaced.count && (count += replaced.count, story.kind === "footnote" || story.kind === "endnote" ? notes[story.kind].set(story.id, replaced.blocks) : (story.kind === "header" || story.kind === "footer") && (model = writeHeaderFooter(
      tr,
      model,
      story.kind === "header" ? "headers" : "footers",
      story.slot,
      story.sectionIndex,
      replaced.blocks
    )));
  }
  for (let kind of ["footnote", "endnote"])
    notes[kind].size && (model = writeNotes(tr, model, kind, notes[kind]));
  return count;
}
function ownerUnit(box) {
  return {
    story: box.story,
    key: expectDefined(box.ownerKey, "text box owner"),
    group: box.group,
    scope: box.scope,
    doc: expectDefined(box.ownerDoc, "text box owner document"),
    replaceable: true
  };
}
function writeComments(tr, author, entries) {
  let comments = commentThreadsFromDoc(tr.doc);
  if (!comments) return 0;
  let count = 0, next = [...comments];
  for (let [unit, targets] of byUnit(entries)) {
    let index = next.findIndex(
      (comment2) => unit.story.kind === "comment" && comment2.id === unit.story.id
    ), comment = next[index];
    if (!comment || !unit.replaceable) continue;
    let edited = editCommentText(
      comment,
      author,
      comment.text,
      replacedLines(unit, targets).join(`
`)
    );
    edited && (next[index] = edited, count += targets.length);
  }
  return count && setCommentThreads(tr, next), count;
}
function applyReplacements(view, host, matches, options) {
  let entries = matches.map((match) => ({
    match,
    target: {
      from: match.from,
      to: match.to,
      parts: replacementParts(options.replacement, match, options.wildcards)
    }
  })), open2 = host?.openStory(), main = [], boxes = [], stories = [], inOpen = [], inOpenBoxes = [], comments = [];
  for (let entry of entries) {
    let { unit } = entry.match;
    if (unit.key === "main") main.push(entry);
    else if (host) unit.story.kind === "textBoxes" ? boxes.push(entry) : unit.story.kind === "comment" ? comments.push(entry) : open2 && unit.key === open2.key ? inOpen.push(entry) : open2 && unit.ownerKey === open2.key ? inOpenBoxes.push(entry) : stories.push(entry);
    else continue;
  }
  let count = open2 && (inOpen.length || inOpenBoxes.length) && host?.canEditStories() ? replaceInView(open2.view, inOpen, inOpenBoxes, options.replaceFormat) : 0, tr = main.length ? replaceTargets(
    view.state,
    main.map((entry) => entry.target),
    options.replaceFormat
  ) : view.state.tr;
  count += main.length;
  for (let [unit, targets] of byUnit(boxes))
    rewriteTextBox(tr, { unit, targets }) && (count += targets.length);
  stories.length && host?.canEditStories() && (count += writeStories(tr, host.model(), stories, options.replaceFormat));
  let author = comments.length ? host?.commentAuthor?.() : void 0;
  if (author && (count += writeComments(tr, author, comments)), !tr.docChanged) return count;
  let first = main[0]?.match;
  return first && tr.setSelection(
    TextSelection.near(tr.doc.resolve(tr.mapping.map(first.to, 1)))
  ).scrollIntoView(), view.dispatch(closeHistory(tr)), count;
}

// src/docx/search-result.ts
function storyInfo(story) {
  return story.kind === "header" || story.kind === "footer" ? { kind: story.kind, slot: story.slot, sectionIndex: story.sectionIndex } : { kind: story.kind };
}
var CONTEXT = 40;
function searchResult(match, index) {
  let { doc } = match.unit, $from = doc.resolve(match.from), $to = doc.resolve(match.to), start2 = Math.max(0, $from.parentOffset - CONTEXT), end3 = Math.min($to.parent.content.size, $to.parentOffset + CONTEXT);
  return {
    index,
    story: storyInfo(match.unit.story),
    before: $from.parent.textBetween(start2, $from.parentOffset, " ", ""),
    text: doc.textBetween(match.from, match.to, " ", ""),
    after: $to.parent.textBetween($to.parentOffset, end3, " ", ""),
    textBox: match.unit.textBoxPos !== void 0
  };
}

// src/docx/search-controller.ts
var SearchController = class {
  constructor(getView, stories) {
    this.getView = getView;
    this.stories = stories;
    this.scope = stories ? "all" : "main";
  }
  getView;
  stories;
  query = "";
  options = {};
  units = [];
  matches = [];
  activeIndex = -1;
  invalid = false;
  placed;
  scope;
  get status() {
    let story = this.matches[this.activeIndex]?.unit.story;
    return {
      query: this.query,
      hasFormat: hasFormatCriteria(this.options.format),
      count: this.matches.length,
      active: this.activeIndex < 0 ? 0 : this.activeIndex + 1,
      readOnly: !this.getView()?.editable,
      invalid: this.invalid,
      ...story && { story: storyInfo(story) },
      scope: this.scope
    };
  }
  /** Limits Find, Replace and the results to one Find In choice (`all`, the default, is every story). */
  setScope(scope) {
    return this.scope = this.stories ? scope : "main", this.refresh();
  }
  /** The Find In choices this document has, in the dialog's order (Main Document always). */
  scopes() {
    let view = this.getView();
    if (!view || !this.stories) return ["main"];
    let present = new Set(
      searchUnits(view.state.doc, this.stories.model()).map((unit) => unit.scope)
    );
    return FIND_SCOPES.filter((scope) => scope === "main" || present.has(scope));
  }
  /** Every match with its story and context, in search order. */
  results() {
    return this.matches.map(searchResult);
  }
  /** Selects the match at `index` of `results()`, as Find Next would reach it. */
  selectResult(index) {
    return !this.getView() || !this.matches[index] ? null : this.select(index);
  }
  search(query, options = this.options) {
    return this.query = query, this.options = options, this.refresh();
  }
  refresh() {
    let view = this.getView();
    if (this.matches = [], this.units = [], this.invalid = false, view && (this.query || hasFormatCriteria(this.options.format))) {
      let open2 = this.stories?.openStory(), units = this.units = this.stories ? searchUnits(
        view.state.doc,
        this.stories.model(),
        open2 && { key: open2.key, doc: open2.view.state.doc },
        this.scope
      ) : mainUnits(view.state.doc);
      try {
        this.matches = findUnitMatches(units, this.query, this.options);
      } catch (error) {
        if (!(error instanceof FindPatternError)) throw error;
        this.invalid = true;
      }
    }
    return this.activeIndex = this.indexAtSelection(), this.status;
  }
  findNext() {
    if (this.refresh(), !this.getView() || !this.matches.length) return null;
    let next = this.activeIndex + 1;
    if (this.activeIndex < 0) {
      let cursor = this.cursor();
      next = this.matches.findIndex(
        (match) => match.order > cursor.order || match.order === cursor.order && match.from >= cursor.pos
      ), next < 0 && (next = 0);
    }
    return this.select(next % this.matches.length);
  }
  findPrevious() {
    if (this.refresh(), !this.getView() || !this.matches.length) return null;
    let previous = this.activeIndex - 1;
    if (this.activeIndex < 0) {
      let cursor = this.cursor();
      previous = -1;
      for (let index = this.matches.length - 1; index >= 0; index--) {
        let match = this.matches[index];
        if (match.order < cursor.order || match.order === cursor.order && match.from < cursor.pos) {
          previous = index;
          break;
        }
      }
      previous < 0 && (previous = this.matches.length - 1);
    }
    return this.select((previous + this.matches.length) % this.matches.length);
  }
  replaceOne(replacement, replaceFormat) {
    let view = this.getView();
    if (!view?.editable || !this.query && !hasFormatCriteria(this.options.format) || (this.refresh(), this.activeIndex < 0 && !this.findNext())) return false;
    let match = this.matches[this.activeIndex];
    return match ? this.replace(view, [match], replacement, replaceFormat) > 0 : false;
  }
  replaceAll(replacement, replaceFormat) {
    let view = this.getView();
    return !view?.editable || !this.query && !hasFormatCriteria(this.options.format) || (this.refresh(), !this.matches.length) ? 0 : (this.matches.some((match) => match.unit.key !== "main") && this.stories?.closeStory(), this.replace(view, [...this.matches], replacement, replaceFormat));
  }
  /** A placed match, the open story's selection, or the body caret, as a search-order position. */
  cursor() {
    let orderOf = (key3) => this.units.findIndex((unit) => unit.key === key3), placed = this.currentPlaced();
    if (placed && orderOf(placed.key) >= 0) return { order: orderOf(placed.key), pos: placed.from };
    let open2 = this.stories?.openStory();
    if (open2 && orderOf(open2.key) >= 0)
      return { order: orderOf(open2.key), pos: open2.view.state.selection.from };
    let main = orderOf("main");
    return main < 0 ? { order: -1, pos: 0 } : { order: main, pos: this.getView()?.state.selection.from ?? 0 };
  }
  /** Where a selection is: the open story editor, or the body (`main`). */
  selectionHost() {
    let open2 = this.stories?.openStory();
    if (open2) return { key: open2.key, selection: open2.view.state.selection };
    let selection = this.getView()?.state.selection;
    return selection && { key: "main", selection };
  }
  currentPlaced() {
    let placed = this.placed, host = this.selectionHost();
    if (!placed || !host || host.key !== placed.host) return;
    let { from, to } = host.selection;
    return from === placed.selection.from && to === placed.selection.to ? placed : void 0;
  }
  indexAtSelection() {
    let same = (key3, range) => (match) => match.unit.key === key3 && match.from === range.from && match.to === range.to, placed = this.currentPlaced();
    if (placed) return this.matches.findIndex(same(placed.key, placed));
    let host = this.selectionHost();
    return host ? this.matches.findIndex(same(host.key, host.selection)) : -1;
  }
  select(index) {
    let view = this.getView(), match = expectDefined(this.matches[index], "search match"), { unit } = match, place3 = () => {
      let host = this.selectionHost();
      host && (this.placed = {
        key: unit.key,
        from: match.from,
        to: match.to,
        host: host.key,
        selection: { from: host.selection.from, to: host.selection.to }
      });
    };
    this.placed = void 0;
    let { story } = unit;
    if (unit.key === "main" || story.kind === "textBoxes" || story.kind === "comment") {
      if (this.stories?.closeStory(), story.kind === "comment") this.stories?.showComment?.(story.id);
      else {
        let { doc } = view.state, selection = unit.textBoxPos === void 0 ? TextSelection.create(doc, match.from, match.to) : NodeSelection.create(doc, unit.textBoxPos);
        view.dispatch(view.state.tr.setSelection(selection).scrollIntoView());
      }
      unit.key !== "main" && place3();
    } else unit.textBoxPos !== void 0 ? (this.stories?.showStory(story, unit.textBoxPos, unit.textBoxPos + 1), place3()) : (this.stories?.showStory(story, match.from, match.to), this.stories?.openStory()?.key !== unit.key && place3());
    let settled = this.indexAtSelection();
    return this.activeIndex = settled < 0 ? index : settled, match;
  }
  /** Replaces the matches, one undoable step per story; the count replaced, 0 if invalid. */
  replace(view, matches, replacement, replaceFormat) {
    if (hasReplaceFormat(replaceFormat) && refusesFormatting(view)) return 0;
    try {
      let count = applyReplacements(view, this.stories, matches, {
        replacement,
        wildcards: !!this.options.wildcards,
        ...replaceFormat ? { replaceFormat } : {}
      });
      return this.placed = void 0, this.refresh(), count;
    } catch (error) {
      if (!(error instanceof FindPatternError)) throw error;
      return this.invalid = true, 0;
    }
  }
};
var DEFAULT_FONTS = ["Calibri", "Arial", "Times New Roman", "Georgia", "Verdana", "Courier New"], DEFAULT_STYLES = [
  "Normal",
  "Heading1",
  "Heading2",
  "Heading3",
  "Heading4",
  "Title",
  "Subtitle",
  "Quote"
], HIGHLIGHTS = [
  "yellow",
  "green",
  "cyan",
  "magenta",
  "blue",
  "red",
  "none"
], ALIGNMENTS2 = ["left", "center", "right", "justify"];
function makeSelect(label, options, ariaLabel) {
  let el = document.createElement("select");
  el.setAttribute("aria-label", ariaLabel), el.dataset.formatField = label;
  for (let [value, text] of options) {
    let opt = document.createElement("option");
    opt.value = value, opt.textContent = text, el.append(opt);
  }
  return el;
}
function triState(name, label) {
  return makeSelect(
    name,
    [
      ["", `${label}: Any`],
      ["on", label],
      ["off", `Not ${label}`]
    ],
    label
  );
}
function createFormatPicker(kind, onChange, getStyles) {
  let prefix = kind === "find" ? "Find format" : "Replace format", fieldset2 = document.createElement("fieldset");
  fieldset2.className = "dve-search-format", fieldset2.dataset.formatKind = kind;
  let legend = document.createElement("legend");
  legend.textContent = prefix;
  let fontSelect = makeSelect(
    "fontFamily",
    [["", "Font: Any"], ...DEFAULT_FONTS.map((f) => [f, f])],
    `${prefix} font`
  ), sizeInput = document.createElement("input");
  sizeInput.type = "number", sizeInput.min = "4", sizeInput.max = "1638", sizeInput.step = "0.5", sizeInput.placeholder = "pt", sizeInput.className = "dve-search-size", sizeInput.setAttribute("aria-label", `${prefix} size`), sizeInput.dataset.formatField = "fontSizePt";
  let boldSelect = triState("bold", "Bold"), italicSelect = triState("italic", "Italic"), underlineSelect = triState("underline", "Underline"), colorInput = document.createElement("input");
  colorInput.type = "text", colorInput.placeholder = "#RRGGBB", colorInput.className = "dve-search-color", colorInput.setAttribute("aria-label", `${prefix} color`), colorInput.dataset.formatField = "color";
  let highlightSelect = makeSelect(
    "highlight",
    [["", "Highlight: Any"], ...HIGHLIGHTS.map((h) => [h, h])],
    `${prefix} highlight`
  ), alignSelect = makeSelect(
    "alignment",
    [["", "Alignment: Any"], ...ALIGNMENTS2.map((a) => [a, a])],
    `${prefix} alignment`
  ), styleIds = [.../* @__PURE__ */ new Set([...DEFAULT_STYLES, ...getStyles?.() ?? []])], styleSelect = makeSelect(
    "styleId",
    [["", "Style: Any"], ...styleIds.map((s) => [s, s])],
    `${prefix} style`
  ), clearBtn = document.createElement("button");
  clearBtn.type = "button", clearBtn.textContent = "No Formatting", clearBtn.setAttribute("aria-label", `${prefix}: No Formatting`);
  let summary = document.createElement("span");
  summary.className = "dve-search-format-summary", summary.dataset.formatSummary = kind;
  let read = () => {
    let out = {};
    fontSelect.value && (out.fontFamily = fontSelect.value);
    let size = Number.parseFloat(sizeInput.value);
    Number.isFinite(size) && size > 0 && (out.fontSizePt = size), boldSelect.value === "on" ? out.bold = true : boldSelect.value === "off" && (out.bold = false), italicSelect.value === "on" ? out.italic = true : italicSelect.value === "off" && (out.italic = false), underlineSelect.value === "on" ? out.underline = true : underlineSelect.value === "off" && (out.underline = false);
    let color = colorInput.value.trim();
    return /^#?[0-9a-f]{6}$/i.test(color) && (out.color = color), highlightSelect.value && (out.highlight = highlightSelect.value), alignSelect.value && (out.alignment = alignSelect.value), styleSelect.value && (out.styleId = styleSelect.value), (kind === "find" ? hasFormatCriteria(out) : hasReplaceFormat(out)) ? out : void 0;
  }, clear = () => {
    fontSelect.value = "", sizeInput.value = "", boldSelect.value = "", italicSelect.value = "", underlineSelect.value = "", colorInput.value = "", highlightSelect.value = "", alignSelect.value = "", styleSelect.value = "", onChange();
  };
  for (let control of [
    fontSelect,
    boldSelect,
    italicSelect,
    underlineSelect,
    highlightSelect,
    alignSelect,
    styleSelect
  ])
    control.addEventListener("change", onChange);
  for (let input of [sizeInput, colorInput])
    input.addEventListener("input", onChange);
  return clearBtn.addEventListener("click", clear), fieldset2.append(
    legend,
    fontSelect,
    sizeInput,
    boldSelect,
    italicSelect,
    underlineSelect,
    colorInput,
    highlightSelect,
    alignSelect,
    styleSelect,
    clearBtn,
    summary
  ), {
    element: fieldset2,
    summary,
    value: read,
    clear,
    refreshSummary(locale) {
      let text = formatSummary(locale, read());
      summary.textContent = text ? `${translate(locale, "Format")}: ${text}` : "";
    }
  };
}

// src/docx/search-scope-picker.ts
function createScopePicker(controller, locale, enabled) {
  let element = document.createElement("label");
  element.textContent = "Find in";
  let select = document.createElement("select");
  select.className = "dve-search-scope", select.setAttribute("aria-label", "Find in"), element.append(select), element.hidden = !enabled;
  let signature = "";
  return {
    element,
    select,
    sync() {
      if (!enabled) return;
      let scopes = ["all", ...controller.scopes()];
      scopes.includes(controller.status.scope) || controller.setScope("all");
      let next = `${locale()}|${scopes.join(",")}`;
      next !== signature && (signature = next, select.replaceChildren(
        ...scopes.map((scope) => {
          let option = document.createElement("option");
          return option.value = scope, option.textContent = scopeLabel(locale(), scope), option;
        })
      )), select.value = controller.status.scope;
    }
  };
}

// src/docx/search-panel.ts
var styleText = `
	.dve-search-panel{display:flex;align-items:end;flex-wrap:wrap;gap:8px;padding:9px 12px;border-bottom:1px solid var(--line,#ddd);background:var(--surface,#fff);color:var(--ink,#222);font:12px/1.35 'Segoe UI',Arial,sans-serif}
	.dve-search-panel[hidden]{display:none}
	.dve-search-panel label{display:flex;flex-direction:column;gap:3px;color:var(--muted,#666)}
	.dve-search-panel label[hidden]{display:none}
	.dve-search-panel input[type=search],.dve-search-panel input[type=text]{box-sizing:border-box;width:clamp(130px,20vw,220px);height:29px;padding:4px 7px;border:1px solid var(--line,#ddd);border-radius:3px;background:var(--surface,#fff);color:var(--ink,#222);font:inherit}
	.dve-search-panel .case{flex-direction:row;align-items:center;align-self:center;gap:5px;white-space:nowrap}
	.dve-search-panel .dve-search-options{display:flex;flex-basis:100%;flex-wrap:wrap;gap:6px 16px;padding-top:4px}
	.dve-search-panel .dve-search-options[hidden]{display:none}
	.dve-search-panel .dve-search-options label{flex-direction:row;align-items:center;gap:5px;white-space:nowrap}
	.dve-search-panel .dve-search-options label[aria-disabled=true]{opacity:.55}
	.dve-search-panel select{height:29px;padding:0 6px;border:1px solid var(--line,#ddd);border-radius:3px;background:var(--surface,#fff);color:var(--ink,#222);font:inherit}
	.dve-search-panel button{height:29px;padding:0 9px;border:1px solid var(--line,#ddd);border-radius:3px;background:var(--surface,#fff);color:var(--ink,#222);font:inherit;cursor:pointer}
	.dve-search-panel button:hover:not(:disabled){border-color:var(--blue,#1769aa)}
	.dve-search-panel button:disabled{opacity:.55;cursor:default}
	.dve-search-panel [role=status]{min-width:100px;color:var(--muted,#666)}
	.dve-search-panel .dve-search-story{color:var(--muted,#666);font-style:italic}
	.dve-search-panel .dve-search-format{display:flex;flex-basis:100%;flex-wrap:wrap;align-items:center;gap:6px;margin:4px 0 0;padding:6px 8px;border:1px solid var(--line,#ddd);border-radius:4px}
	.dve-search-panel .dve-search-format legend{padding:0 4px;color:var(--muted,#666);font-size:11px}
	.dve-search-panel .dve-search-size{width:62px;height:29px;padding:4px 6px;border:1px solid var(--line,#ddd);border-radius:3px;background:var(--surface,#fff);color:var(--ink,#222);font:inherit}
	.dve-search-panel .dve-search-color{width:84px;height:29px;padding:4px 6px;border:1px solid var(--line,#ddd);border-radius:3px;background:var(--surface,#fff);color:var(--ink,#222);font:inherit}
	.dve-search-panel .dve-search-format-summary{color:var(--muted,#666);font-size:11px;font-style:italic}
`;
function createSearchPanel(options, initialLocale = "en") {
  let locale = normalizeEditorLocale(initialLocale), controller = new SearchController(options.getView, options.stories), panel = document.createElement("section");
  panel.className = "dve-search-panel", panel.setAttribute("role", "region"), panel.setAttribute("aria-label", "Find and replace"), panel.hidden = true;
  let style = document.createElement("style");
  style.textContent = styleText;
  let findLabel = document.createElement("label");
  findLabel.textContent = "Find text";
  let findInput = document.createElement("input");
  findInput.type = "search", findInput.setAttribute("aria-label", "Find text"), findLabel.append(findInput);
  let replaceLabel = document.createElement("label");
  replaceLabel.textContent = "Replace with";
  let replaceInput = document.createElement("input");
  replaceInput.type = "text", replaceInput.setAttribute("aria-label", "Replace with"), replaceLabel.append(replaceInput);
  let caseLabel = document.createElement("label");
  caseLabel.className = "case";
  let caseInput = document.createElement("input");
  caseInput.type = "checkbox", caseInput.setAttribute("aria-label", "Match case"), caseLabel.append(caseInput, document.createTextNode("Match case"));
  let scopePicker = createScopePicker(controller, () => locale, !!options.stories), scopeSelect = scopePicker.select, button2 = (label) => {
    let el = document.createElement("button");
    return el.type = "button", el.textContent = label, el.setAttribute("aria-label", label), el;
  }, previous = button2("Find previous"), next = button2("Find next"), replace = button2("Replace"), replaceAll = button2("Replace all"), more = button2("More >>");
  more.setAttribute("aria-expanded", "false");
  let close2 = button2("Close search"), result = document.createElement("span");
  result.setAttribute("role", "status"), result.setAttribute("aria-label", "Search results"), result.setAttribute("aria-live", "polite");
  let where = document.createElement("span");
  where.className = "dve-search-story", where.setAttribute("aria-label", "Search location");
  let optionsSection = document.createElement("div");
  optionsSection.className = "dve-search-options", optionsSection.setAttribute("role", "group"), optionsSection.setAttribute("aria-label", "Search options"), optionsSection.hidden = true;
  let optionBoxes = /* @__PURE__ */ new Map();
  for (let [name, text] of OPTION_LABELS) {
    let label = document.createElement("label"), box = document.createElement("input");
    box.type = "checkbox", box.setAttribute("aria-label", text), label.append(box, document.createTextNode(text)), optionsSection.append(label), optionBoxes.set(name, { box, label });
  }
  let lastField = findInput, special = document.createElement("select");
  special.className = "dve-search-special", special.setAttribute("aria-label", "Special characters");
  let placeholder = document.createElement("option");
  placeholder.value = "", placeholder.textContent = "Special characters", special.append(placeholder);
  for (let [label, code] of SPECIAL_CODES) {
    let option = document.createElement("option");
    option.value = code, option.textContent = label, special.append(option);
  }
  let insertCode = (code) => {
    let start2 = lastField.selectionStart ?? lastField.value.length, end3 = lastField.selectionEnd ?? start2;
    lastField.value = lastField.value.slice(0, start2) + code + lastField.value.slice(end3), lastField.setSelectionRange(start2 + code.length, start2 + code.length), lastField.dispatchEvent(new Event("input", { bubbles: true })), lastField.focus();
  };
  special.addEventListener("change", () => {
    special.value && insertCode(special.value), special.value = "";
  });
  for (let field2 of [findInput, replaceInput])
    field2.addEventListener("focus", () => {
      lastField = field2;
    });
  let styleNames = () => Object.keys(options.stories?.model().paragraphStyles?.styles ?? {}), findFormat = createFormatPicker(
    "find",
    () => {
      findFormat.refreshSummary(locale), refreshQuery();
    },
    styleNames
  ), replaceFormat = createFormatPicker(
    "replace",
    () => {
      replaceFormat.refreshSummary(locale);
    },
    styleNames
  );
  optionsSection.append(findFormat.element, replaceFormat.element);
  let checked = (name) => optionBoxes.get(name)?.box.checked === true, currentOptions = () => {
    let format = findFormat.value();
    return {
      matchCase: caseInput.checked,
      wholeWords: checked("wholeWords"),
      wildcards: checked("wildcards"),
      matchPrefix: checked("matchPrefix"),
      matchSuffix: checked("matchSuffix"),
      ignorePunctuation: checked("ignorePunctuation"),
      ignoreWhitespace: checked("ignoreWhitespace"),
      ...format ? { format } : {}
    };
  }, syncWildcards = () => {
    let wildcards = optionBoxes.get("wildcards")?.box.checked ?? false;
    for (let name of WILDCARD_DISABLED) {
      let entry = optionBoxes.get(name);
      entry && (entry.box.disabled = wildcards, entry.label.setAttribute("aria-disabled", String(wildcards)));
    }
  }, renderStatus = (status) => {
    result.textContent = status.invalid ? translate(locale, "Invalid search pattern") : !status.query && !status.hasFormat ? translate(locale, "Enter text to search") : status.count ? status.active ? `${status.active} ${translate(locale, "of")} ${status.count} ${translate(locale, status.count === 1 ? "matches one" : "matches many")}` : `${status.count} ${translate(locale, status.count === 1 ? "matches one" : "matches many")}` : translate(locale, "No matches"), where.textContent = options.stories && status.active ? storyLabel(locale, status.story) : "", replace.disabled = status.readOnly || !status.count, replaceAll.disabled = status.readOnly || !status.count, previous.disabled = next.disabled = !status.count;
  }, refreshQuery = () => renderStatus(controller.search(findInput.value, currentOptions()));
  findInput.addEventListener("input", refreshQuery), scopeSelect.addEventListener("change", () => {
    controller.setScope(scopeSelect.value), renderStatus(controller.search(findInput.value, currentOptions()));
  }), caseInput.addEventListener("change", refreshQuery);
  for (let [name] of OPTION_LABELS)
    optionBoxes.get(name)?.box.addEventListener("change", () => {
      syncWildcards(), refreshQuery();
    });
  more.addEventListener("click", () => {
    let expanded = optionsSection.hidden;
    optionsSection.hidden = !expanded, more.setAttribute("aria-expanded", String(expanded)), more.textContent = translate(locale, expanded ? "<< Less" : "More >>"), more.setAttribute("aria-label", more.textContent);
  });
  let run = (action) => () => {
    let root = panel.getRootNode(), focused = root.activeElement;
    action(), focused instanceof HTMLElement && panel.contains(focused) && root.activeElement !== focused && focused.focus(), renderStatus(controller.status);
  };
  previous.addEventListener(
    "click",
    run(() => controller.findPrevious())
  ), next.addEventListener(
    "click",
    run(() => controller.findNext())
  ), replace.addEventListener(
    "click",
    run(() => controller.replaceOne(replaceInput.value, replaceFormat.value()))
  ), replaceAll.addEventListener(
    "click",
    run(() => controller.replaceAll(replaceInput.value, replaceFormat.value()))
  ), findInput.addEventListener("keydown", (event) => {
    event.key === "Enter" && (event.preventDefault(), event.shiftKey ? previous.click() : next.click());
  }), panel.addEventListener("keydown", (event) => {
    event.key === "Escape" && !panel.hidden && (event.preventDefault(), closePanel());
  });
  let isOpen = false, closePanel = () => {
    isOpen = false, panel.hidden = true, options.onClose?.();
  };
  return close2.addEventListener("click", closePanel), panel.append(
    style,
    findLabel,
    replaceLabel,
    caseLabel,
    scopePicker.element,
    special,
    previous,
    next,
    replace,
    replaceAll,
    more,
    result,
    where,
    close2,
    optionsSection
  ), localizeElement(panel, locale), renderStatus(controller.status), {
    element: panel,
    get isOpen() {
      return isOpen;
    },
    open(focus = "find") {
      isOpen = true, panel.hidden = false, this.refresh(), (focus === "replace" ? replaceInput : findInput).focus();
    },
    close: closePanel,
    refresh() {
      isOpen && (scopePicker.sync(), controller.search(findInput.value, currentOptions()), renderStatus(controller.status));
    },
    setLocale(value) {
      locale = normalizeEditorLocale(value), localizeElement(panel, locale), findFormat.refreshSummary(locale), replaceFormat.refreshSummary(locale), more.textContent = translate(locale, optionsSection.hidden ? "More >>" : "<< Less"), scopePicker.sync(), renderStatus(controller.status);
    }
  };
}

// src/docx/search-story-host.ts
function editorSearchStories(core) {
  let { parts } = core;
  return {
    model: () => core.model,
    openStory: () => {
      let view = parts.activeView(), key3 = parts.activeStoryKey();
      return view && key3 ? { key: key3, view } : void 0;
    },
    showStory: (story, from, to) => {
      core.pages.viewMode === "print" && core.pages.setViewMode("draft"), parts.showStory(story, from, to, core.shell.canvas, core.shell.paper);
    },
    closeStory: () => {
      parts.activeView() && parts.closeOpenStory(false);
    },
    canEditStories: () => core.host.canEditOutsideBody(),
    showComment: (id) => core.shell.review?.showComment(id),
    // Comments shared through a collaboration room change through the room, not the body's history.
    commentAuthor: () => core.canEditBody() && !core.collab.active ? core.reviewAuthor : void 0
  };
}
function closeStoryWhenFindBlurs(core, panel) {
  panel.addEventListener("focusout", (event) => {
    let story = core.parts.activeView(), next = event.relatedTarget instanceof Node ? event.relatedTarget : null;
    !story || panel.contains(next) || story.dom.contains(next) || core.shell.toolbar?.contains(next) || core.parts.closeOpenStory(false);
  });
}

// src/docx/print-vertical-step.ts
var CELL = ".dve-print-cell", ROW = ".dve-print-row";
function rowSibling(row3, direction) {
  let next = direction < 0 ? row3.previousElementSibling : row3.nextElementSibling;
  for (; next && !next.matches(ROW); )
    next = direction < 0 ? next.previousElementSibling : next.nextElementSibling;
  for (; next && next.dataset.repeated === "true"; )
    next = direction < 0 ? next.previousElementSibling : next.nextElementSibling;
  return next ?? void 0;
}
function cellAtX(index, row3, x) {
  let best;
  for (let cell of row3.querySelectorAll(`:scope > ${CELL}`)) {
    if (!cell.dataset.mergeOrigin && !index.cellLines(cell).length) continue;
    let rect = cell.getBoundingClientRect(), distance = Math.max(rect.left - x, x - rect.right, 0);
    (!best || distance < best.distance) && (best = { cell, distance });
  }
  return best?.cell;
}
function lineInRow(index, row3, x, direction, from) {
  let current2 = row3;
  for (; current2; ) {
    let cell = cellAtX(index, current2, x);
    if (!cell) return;
    let owner = cell.dataset.mergeOrigin;
    if (!owner || owner !== from) {
      let lines = owner ? index.mergeLines(owner) : index.cellLines(cell);
      return direction < 0 ? lines.at(-1) : lines[0];
    }
    current2 = rowSibling(current2, direction);
  }
}
function nestedStep(index, cell, line, direction, x) {
  if (!cell.querySelector('[data-nested="true"]')) return;
  let from = line.getBoundingClientRect(), best;
  for (let candidate of index.cellLines(cell)) {
    if (candidate === line || candidate.closest('[data-repeated="true"]')) continue;
    let rect = candidate.getBoundingClientRect(), dy = direction < 0 ? from.top - rect.bottom : rect.top - from.bottom;
    if (dy < -1) continue;
    let dx = Math.max(rect.left - x, x - rect.right, 0);
    (!best || dy < best.dy - 1 || Math.abs(dy - best.dy) <= 1 && dx < best.dx) && (best = { line: candidate, dy, dx });
  }
  return best?.line;
}
function stepVertical(index, line, direction, x) {
  let cell = line.closest(CELL), owner = cell?.dataset.mergeOrigin, target = index.adjacent(line, direction);
  if (cell) {
    let inside = nestedStep(index, cell, line, direction, x);
    if (inside) return inside;
    if (target !== line && target.closest(CELL) === cell) return target;
    if (owner) {
      let lines2 = index.mergeLines(owner), at = lines2.indexOf(line);
      if (at >= 0 && lines2[at + direction]) return lines2[at + direction];
    }
    let row4 = cell.closest(ROW), sibling = row4 && rowSibling(row4, direction), found = sibling && lineInRow(index, sibling, x, direction, owner);
    if (found) return found;
    let table = cell.closest(".dve-print-table"), lines = table ? [...table.querySelectorAll(".dve-print-line[data-block-id]")].filter(
      (candidate) => index.has(candidate) && !candidate.closest('[data-repeated="true"]')
    ) : [line];
    target = index.adjacent((direction < 0 ? lines[0] : lines.at(-1)) ?? line, direction);
  }
  for (let next = index.adjacent(target, direction); target.closest('[data-repeated="true"]') && next !== target; next = index.adjacent(target, direction))
    target = next;
  let row3 = target.closest(ROW);
  return row3 && row3 !== line.closest(ROW) && !row3.contains(line) ? lineInRow(index, row3, x, direction, owner) ?? target : target;
}

// src/docx/print-editing-geometry.ts
function glyphRect(element, from, to = from) {
  let start2 = Number(element.dataset.sourceStart), end3 = Number(element.dataset.sourceEnd), text = element.firstChild, box = element.getBoundingClientRect();
  if (text?.nodeType === Node.TEXT_NODE && end3 > start2) {
    let length = text.textContent?.length ?? 0, offset = (value) => Math.max(0, Math.min(length, Math.round((value - start2) * length / (end3 - start2)))), range = element.ownerDocument.createRange();
    if (range.setStart(text, offset(from)), range.setEnd(text, offset(to)), typeof range.getBoundingClientRect == "function") {
      let measured = range.getBoundingClientRect();
      if (measured.height) return measured;
    }
  }
  let ratio = end3 > start2 ? Math.max(0, Math.min(1, (from - start2) / (end3 - start2))) : 0, width = end3 > start2 ? box.width * Math.max(0, Math.min(1, (to - from) / (end3 - start2))) : box.width;
  return new DOMRect(box.left + box.width * ratio, box.top, from === to ? 0 : width, box.height);
}
function caretRect(line, offset) {
  let fragments = [...line.querySelectorAll("[data-source-start]")], fragment = fragments.find(
    (el) => Number(el.dataset.sourceStart) <= offset && Number(el.dataset.sourceEnd) >= offset
  ) ?? fragments.at(-1), rect = fragment ? glyphRect(fragment, offset) : line.getBoundingClientRect(), lineRect = line.getBoundingClientRect();
  return new DOMRect(fragment ? rect.left : lineRect.left, lineRect.top, 0, lineRect.height);
}

// src/docx/print-caret-affinity.ts
var start = (line) => Number(line.dataset.sourceStart), end2 = (line) => Number(line.dataset.sourceEnd);
function candidateLines(block, offset) {
  return block.filter((line) => start(line) <= offset && end2(line) >= offset);
}
function lineForCaret(block, offset, affinity) {
  let candidates = candidateLines(block, offset);
  return candidates.length ? affinity === "upstream" ? candidates[0] : candidates.at(-1) : block.filter((line) => start(line) <= offset).at(-1);
}
function affinityOnLine(line, offset, block) {
  if (offset < end2(line) || offset <= start(line)) return "downstream";
  let position = block.indexOf(line);
  return position >= 0 && block.slice(position + 1).some((later) => start(later) <= offset) ? "upstream" : "downstream";
}

// src/docx/print-keyboard-navigation.ts
function printKeyboardNavigation(options) {
  let { active: active2, getView, index, position, select, resolveHit, scrollContainer, affinity } = options, verticalX;
  return (event) => {
    let pageKey = event.key === "PageUp" || event.key === "PageDown", boundaryKey = event.ctrlKey && (event.key === "Home" || event.key === "End");
    if (!active2() || event.altKey || event.metaKey || event.ctrlKey && !pageKey && !boundaryKey || event.isComposing)
      return;
    let view = getView();
    if (!view || view.composing) return;
    if (boundaryKey) {
      index.update(view.state.doc);
      let boundary = (event.key === "Home" ? TextSelection.atStart(view.state.doc) : TextSelection.atEnd(view.state.doc)).head, paragraph3 = index.at(boundary);
      paragraph3 && select(paragraph3.id, boundary - paragraph3.start, event.shiftKey) && event.preventDefault();
      return;
    }
    if (!["ArrowUp", "ArrowDown", "Home", "End", "PageUp", "PageDown"].includes(event.key)) {
      verticalX = void 0;
      return;
    }
    index.update(view.state.doc);
    let head = view.state.selection.head, paragraph2 = index.at(head);
    if (!paragraph2) return;
    let line = lineForCaret(index.block(paragraph2.id), head - paragraph2.start, affinity());
    if (!line) return;
    let target = line, offset;
    if (event.key === "Home" || event.key === "End")
      verticalX = void 0, offset = event.key === "Home" ? Number(line.dataset.sourceStart) : Math.max(
        Number(line.dataset.sourceStart),
        ...[...line.querySelectorAll("[data-source-end]")].map(
          (fragment) => Number(fragment.dataset.sourceEnd)
        )
      );
    else if (pageKey) {
      let direction = event.key === "PageUp" ? -1 : 1;
      if (verticalX ??= caretRect(line, head - paragraph2.start).left, event.ctrlKey)
        target = index.pageStep(line, direction), offset = Number(target.dataset.sourceStart);
      else {
        let viewport = scrollContainer.getBoundingClientRect(), caret = caretRect(line, head - paragraph2.start), top = Math.max(0, viewport.top), bottom = Math.min(window.innerHeight, viewport.bottom), y = event.shiftKey ? direction < 0 ? top + 1 : bottom - 1 : caret.top + direction * (bottom - top);
        target = index.nearest(verticalX, y) ?? line, offset = resolveHit(target, verticalX)?.offset ?? Number(target.dataset.sourceStart), event.shiftKey || (scrollContainer.scrollTop += direction * (bottom - top));
      }
    } else {
      let base = position(line.dataset.blockId, 0);
      verticalX ??= caretRect(line, head - base).left, target = stepVertical(index, line, event.key === "ArrowUp" ? -1 : 1, verticalX), offset = resolveHit(target, verticalX)?.offset ?? Number(target.dataset.sourceStart);
    }
    let targetBlock = index.block(target.dataset.blockId), side = affinityOnLine(target, offset, targetBlock);
    select(target.dataset.blockId, offset, event.shiftKey, side) && (event.preventDefault(), target.scrollIntoView?.({ block: "nearest", inline: "nearest" }));
  };
}

// src/docx/print-drag-scroll.ts
function createPrintDragScroll(viewport, selectAt) {
  let frame, point, lastTime = 0, destroyed = false;
  function bounds() {
    let rect = viewport.getBoundingClientRect();
    return {
      left: rect.left,
      right: rect.right,
      top: Math.max(0, rect.top),
      bottom: Math.min(window.innerHeight, rect.bottom)
    };
  }
  function velocity(y, top, bottom) {
    let band = Math.min(32, (bottom - top) / 3);
    return band <= 0 ? 0 : y < top + band ? -Math.min(24, 24 * (top + band - y) / band) : y > bottom - band ? Math.min(24, 24 * (y - bottom + band) / band) : 0;
  }
  function tick(time) {
    if (frame = void 0, !point || destroyed) return;
    let box = bounds(), speed = velocity(point.y, box.top, box.bottom);
    if (!speed) return;
    let elapsed = lastTime ? Math.min(64, time - lastTime) : 16;
    lastTime = time;
    let old = viewport.scrollTop, max = Math.max(0, viewport.scrollHeight - viewport.clientHeight);
    viewport.scrollTop = Math.max(0, Math.min(max, old + speed * elapsed / 16)), viewport.scrollTop !== old && (selectAt(
      Math.max(box.left + 1, Math.min(box.right - 1, point.x)),
      Math.max(box.top + 1, Math.min(box.bottom - 1, point.y))
    ), frame = requestAnimationFrame(tick));
  }
  return {
    update(x, y) {
      if (destroyed) return;
      point = { x, y };
      let box = bounds();
      frame === void 0 && velocity(y, box.top, box.bottom) && (lastTime = 0, frame = requestAnimationFrame(tick));
    },
    stop() {
      point = void 0, lastTime = 0, frame !== void 0 && cancelAnimationFrame(frame), frame = void 0;
    },
    destroy() {
      this.stop(), destroyed = true;
    }
  };
}

// src/docx/print-editing-index.ts
var PrintEditingIndex = class {
  constructor(pages) {
    this.pages = pages;
  }
  pages;
  doc;
  root;
  renderVersion;
  paragraphs = [];
  positions = /* @__PURE__ */ new Map();
  byBlock = /* @__PURE__ */ new Map();
  byMerge = /* @__PURE__ */ new Map();
  lines = [];
  renderedLines = [];
  pageLines = /* @__PURE__ */ new Map();
  linePositions = /* @__PURE__ */ new Map();
  update(doc) {
    let documentChanged = this.doc !== doc, idsChanged = false;
    if (documentChanged) {
      let prevSize = this.positions.size, prevPositions = this.positions;
      this.doc = doc, this.paragraphs = [], this.positions = /* @__PURE__ */ new Map(), doc.descendants((node, pos) => {
        if (node.type.name !== "paragraph") return true;
        let paragraph2 = {
          id: String(node.attrs.id),
          start: pos + 1,
          end: pos + 1 + node.content.size
        };
        return this.paragraphs.push(paragraph2), this.positions.has(paragraph2.id) || (this.positions.set(paragraph2.id, paragraph2), prevPositions.has(paragraph2.id) || (idsChanged = true)), false;
      }), this.positions.size !== prevSize && (idsChanged = true);
    }
    let root = this.pages.firstElementChild, renderVersion = root?.dataset.renderVersion, renderChanged = root !== this.root || renderVersion !== this.renderVersion;
    if (!(!renderChanged && !idsChanged)) {
      if (renderChanged) {
        let nodes = this.pages.querySelectorAll(".dve-print-line[data-block-id]");
        this.renderedLines = [];
        for (let i = 0; i < nodes.length; i++) {
          let line = nodes[i];
          this.renderedLines.push({
            line,
            id: line.dataset.blockId,
            // A repeated table header row is a copy of the row on its first page: the caret and
            // selection belong to that original, never to the copies drawn on later pages.
            repeated: !!line.closest('[data-repeated="true"]'),
            mergeOrigin: line.closest("[data-merge-origin]")?.dataset.mergeOrigin,
            page: line.closest(".dve-print-page") ?? this.pages
          });
        }
      }
      this.root = root, this.renderVersion = renderVersion, this.byBlock.clear(), this.byMerge.clear(), this.pageLines.clear(), this.linePositions.clear(), this.lines = [];
      for (let i = 0; i < this.renderedLines.length; i++) {
        let entry = this.renderedLines[i];
        if (!this.positions.has(entry.id)) continue;
        if (!entry.repeated) {
          let block = this.byBlock.get(entry.id) ?? [];
          block.push(entry.line), this.byBlock.set(entry.id, block);
          let owner = entry.mergeOrigin;
          if (owner) {
            let lines = this.byMerge.get(owner) ?? [];
            lines.push(entry.line), this.byMerge.set(owner, lines);
          }
        }
        let pageRows = this.pageLines.get(entry.page) ?? [];
        pageRows.push(entry.line), this.pageLines.set(entry.page, pageRows), this.linePositions.set(entry.line, this.lines.length), this.lines.push(entry.line);
      }
    }
  }
  position(id, offset) {
    let paragraph2 = this.positions.get(id);
    return paragraph2 ? paragraph2.start + Math.max(0, Math.min(offset, paragraph2.end - paragraph2.start)) : void 0;
  }
  firstEndingAtOrAfter(pos) {
    let low = 0, high = this.paragraphs.length;
    for (; low < high; ) {
      let mid = low + high >>> 1;
      this.paragraphs[mid].end < pos ? low = mid + 1 : high = mid;
    }
    return low;
  }
  *between(from, to) {
    for (let i = this.firstEndingAtOrAfter(from); i < this.paragraphs.length; i++) {
      let paragraph2 = this.paragraphs[i];
      if (paragraph2.start > to) break;
      yield paragraph2;
    }
  }
  at(pos) {
    let paragraph2 = this.paragraphs[this.firstEndingAtOrAfter(pos)];
    return paragraph2 && paragraph2.start <= pos ? paragraph2 : void 0;
  }
  block(id) {
    return this.byBlock.get(id) ?? [];
  }
  has(line) {
    return this.linePositions.has(line);
  }
  cellLines(cell) {
    return [...cell.querySelectorAll(".dve-print-line[data-block-id]")].filter(
      (line) => this.has(line)
    );
  }
  mergeLines(id) {
    return this.byMerge.get(id) ?? [];
  }
  adjacent(line, direction) {
    return this.lines[(this.linePositions.get(line) ?? -1) + direction] ?? line;
  }
  pageStep(line, direction) {
    let page = line.closest(".dve-print-page") ?? this.pages, pages = [...this.pageLines.keys()];
    return this.pageLines.get(pages[pages.indexOf(page) + direction])?.[0] ?? line;
  }
  nearest(x, y, cell) {
    let distance = (rect) => Math.hypot(
      Math.max(rect.left - x, x - rect.right, 0),
      Math.max(rect.top - y, y - rect.bottom, 0)
    ), candidates = cell ? this.cellLines(cell) : [];
    if (!candidates.length && cell?.dataset.mergeOrigin && (candidates = this.mergeLines(cell.dataset.mergeOrigin)), !candidates.length) {
      let bestDistance2 = 1 / 0;
      for (let [page, lines] of this.pageLines) {
        let score = distance(page.getBoundingClientRect());
        score < bestDistance2 && (candidates = lines, bestDistance2 = score);
      }
    }
    let best, bestDistance = 1 / 0;
    for (let line of candidates) {
      let score = distance(line.getBoundingClientRect());
      score < bestDistance && (best = line, bestDistance = score);
    }
    return best;
  }
  clear() {
    this.doc = void 0, this.root = void 0, this.paragraphs = [], this.positions.clear(), this.pageLines.clear(), this.byBlock.clear(), this.byMerge.clear(), this.lines = [], this.renderedLines = [], this.linePositions.clear();
  }
};
function selectInlineObject(view, target, position) {
  let picture = target instanceof Element ? target.closest(".dve-print-picture") : null, line = picture?.closest(".dve-print-line[data-block-id]");
  if (!picture || !line || picture.classList.contains("dve-print-float")) return false;
  let pos = position(line.dataset.blockId, Number(picture.dataset.sourceStart)), node = pos === void 0 ? null : view.state.doc.nodeAt(pos);
  return pos === void 0 || node?.type.name !== "image" && node?.type.name !== "equation" ? false : (view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, pos))), view.focus(), true);
}

// src/docx/print-reveal.ts
function flashRects(pages, rects) {
  if (pages.querySelector(":scope > .dve-print-reveal-layer")?.remove(), !rects.length) return false;
  let layer = pages.ownerDocument.createElement("div");
  layer.className = "dve-print-reveal-layer", layer.setAttribute("aria-hidden", "true");
  let parent = pages.getBoundingClientRect(), scale = (pages.offsetWidth ? parent.width / pages.offsetWidth : 1) || 1;
  for (let rect of rects) {
    let box = pages.ownerDocument.createElement("div");
    box.className = "dve-print-reveal", Object.assign(box.style, {
      left: `${(rect.left - parent.left) / scale}px`,
      top: `${(rect.top - parent.top) / scale}px`,
      width: `${rect.width / scale}px`,
      height: `${rect.height / scale}px`
    }), layer.append(box);
  }
  return pages.append(layer), layer.firstElementChild?.scrollIntoView?.({ block: "center", inline: "nearest" }), setTimeout(() => layer.remove(), 1600), true;
}

// src/docx/print-editing.ts
function unionBox(rects) {
  let left = Math.min(...rects.map((rect) => rect.left)), top = Math.min(...rects.map((rect) => rect.top)), right = Math.max(...rects.map((rect) => rect.right)), bottom = Math.max(...rects.map((rect) => rect.bottom));
  return { left, top, width: right - left, height: bottom - top };
}
function createPrintEditingBridge(pages, paper, getView, resolveHit, scrollContainer = pages.parentElement ?? pages, ensureBlock, shadedRanges2) {
  let active2 = false, destroyed = false, listeners = new AbortController(), index = new PrintEditingIndex(pages), dragScroll = createPrintDragScroll(scrollContainer, extendAt), nativeX = 0, nativeY = 0, dragging = false, skipScroll = false, previousDoc, previousHead = -1, affinity = "downstream", affinityHead = -1, overlay = document.createElement("div");
  overlay.className = "dve-print-selection-layer", overlay.setAttribute("aria-hidden", "true");
  let frame;
  function position(blockId, offset) {
    let view = getView();
    if (!(!view || view.isDestroyed || destroyed))
      return index.update(view.state.doc), index.position(blockId, offset);
  }
  function createBox(rect, parent, scale, caret = false) {
    let element = document.createElement("div");
    return element.className = caret ? "dve-print-caret" : "dve-print-selection", Object.assign(element.style, {
      left: `${(rect.left - parent.left) / (scale || 1)}px`,
      top: `${(rect.top - parent.top) / (scale || 1)}px`,
      width: `${caret ? 1 : rect.width / (scale || 1)}px`,
      height: `${rect.height / (scale || 1)}px`
    }), element;
  }
  function draw() {
    if (frame = void 0, overlay.replaceChildren(), destroyed || !active2 || pages.hidden) return;
    let view = getView();
    if (!view || view.isDestroyed) return;
    overlay.isConnected || pages.append(overlay), view.dom.hasAttribute("tabindex") || (view.dom.tabIndex = 0, view.dom.dataset.printTabstop = "true");
    let { from, to, head, empty } = view.state.selection, { $head } = view.state.selection;
    $head.parent.type.name === "paragraph" && ensureBlock?.(String($head.parent.attrs.id), $head.parentOffset);
    let caret, selectionRects = [];
    index.update(view.state.doc);
    for (let { id, start: start2, end: end3 } of index.between(from, to)) {
      if (head < start2 || head > end3) continue;
      let offset = head - start2, line = lineForCaret(
        index.block(id),
        offset,
        head === affinityHead ? affinity : "downstream"
      );
      line && (caret = caretRect(line, offset));
    }
    empty || selectionRects.push(...rangeRects(from, to));
    let shadedRects = (shadedRanges2?.() ?? []).flatMap(
      (range) => shadedBoxes(range).map((rect) => ({ rect, range }))
    ), showCaret = !!(caret && view.hasFocus() && !(view.state.selection instanceof NodeSelection));
    if (selectionRects.length === 0 && shadedRects.length === 0 && !showCaret) return;
    let parent = pages.getBoundingClientRect(), scale = pages.offsetWidth ? parent.width / pages.offsetWidth : 1, batch = document.createDocumentFragment();
    for (let { rect, range } of shadedRects) {
      let box = createBox(rect, parent, scale);
      box.className = range.className, range.part && box.setAttribute("part", range.part), batch.append(box);
    }
    for (let rect of selectionRects)
      batch.append(createBox(rect, parent, scale, false));
    let marker2;
    if (showCaret && caret && (marker2 = createBox(caret, parent, scale, true), empty || (marker2.style.background = "transparent", marker2.style.animation = "none"), batch.append(marker2)), overlay.append(batch), marker2 && caret) {
      let settle = skipScroll;
      if (skipScroll = false, !dragging && !settle && !view.composing && !scrollContainer.classList.contains("dve-inking") && (previousDoc !== view.state.doc || previousHead !== head) && marker2.scrollIntoView?.({ block: "nearest", inline: "nearest" }), previousDoc = view.state.doc, previousHead = head, !view.composing)
        try {
          let source = view.coordsAtPos(head), inputScale = paper.offsetWidth ? paper.getBoundingClientRect().width / paper.offsetWidth : 1;
          nativeX += (caret.left - source.left) / (inputScale || 1), nativeY += (caret.top - source.top) / (inputScale || 1), paper.style.translate = `${nativeX}px ${nativeY}px`;
        } catch {
        }
    }
  }
  function rangeRects(from, to) {
    return rangeLines(from, to).flatMap((line) => line.rects);
  }
  function rangeLines(from, to) {
    let lines = [];
    for (let { id, start: start2, end: end3 } of index.between(from, to))
      if (!(from > end3 || to < start2))
        for (let line of index.block(id)) {
          let a = Math.max(from - start2, Number(line.dataset.sourceStart)), b = Math.min(to - start2, Number(line.dataset.sourceEnd));
          if (b <= a) continue;
          let rects = [];
          for (let fragment of line.querySelectorAll("[data-source-start]")) {
            let low = Math.max(a, Number(fragment.dataset.sourceStart)), high = Math.min(b, Number(fragment.dataset.sourceEnd));
            high > low && rects.push(glyphRect(fragment, low, high));
          }
          rects.length && lines.push({ line, rects });
        }
    return lines;
  }
  function shadedBoxes(range) {
    let lines = rangeLines(range.from, range.to);
    if (range.box !== "block") return lines.map(({ rects }) => unionBox(rects));
    let boxes = [], area;
    for (let { line } of lines) {
      let column = line.closest(".dve-print-column") ?? line.closest(".dve-print-page");
      area?.column === column ? area.rects.push(line.getBoundingClientRect()) : (area && boxes.push(unionBox(area.rects)), area = { column, rects: [line.getBoundingClientRect()] });
    }
    return area && boxes.push(unionBox(area.rects)), boxes;
  }
  function currentHead() {
    return getView()?.state.selection.head ?? -1;
  }
  function refresh() {
    destroyed || (frame !== void 0 && cancelAnimationFrame(frame), frame = requestAnimationFrame(draw));
  }
  function select(blockId, offset, extend = false, side = "downstream") {
    let view = getView(), target = position(blockId, offset);
    return !view || target === void 0 ? false : (view.dispatch(
      view.state.tr.setSelection(
        TextSelection.create(view.state.doc, extend ? view.state.selection.anchor : target, target)
      )
    ), affinity = side, affinityHead = view.state.selection.head, view.dom.hasAttribute("tabindex") || (view.dom.tabIndex = 0, view.dom.dataset.printTabstop = "true"), view.focus(), refresh(), true);
  }
  function hit(event) {
    let found = locate(event);
    if (found)
      return { ...found.target, affinity: sideOf(found.line, found.target) };
  }
  function sideOf(line, target) {
    return affinityOnLine(line, target.offset, index.block(target.blockId));
  }
  function locate(event) {
    let target = pages.getRootNode().elementFromPoint?.(event.clientX, event.clientY), line = target?.closest(".dve-print-line[data-block-id]"), view = getView();
    if (!view || view.isDestroyed) return;
    if (index.update(view.state.doc), line && pages.contains(line) && (index.has(line) || !line.closest("[data-merge-origin]"))) {
      let resolved2 = resolveHit(target, event.clientX);
      return resolved2 ? { line, target: resolved2 } : void 0;
    }
    let origin = event.target instanceof Element ? event.target : target;
    if (origin?.closest('button, a, input, textarea, select, [contenteditable="true"]'))
      return;
    let cell = origin?.closest(".dve-print-cell") ?? void 0, owner = cell?.dataset.mergeOrigin;
    owner && !index.mergeLines(owner).length && index.position(owner, 0) !== void 0 && (ensureBlock?.(owner, 0), index.update(view.state.doc));
    let nearest = index.nearest(event.clientX, event.clientY, cell);
    if (!nearest) return;
    let resolved = resolveHit(nearest, event.clientX);
    return resolved ? { line: nearest, target: resolved } : void 0;
  }
  function selectNearest(x, y) {
    let view = getView();
    if (!active2 || !view || view.isDestroyed) return false;
    index.update(view.state.doc);
    let line = index.nearest(x, y), target = line && resolveHit(line, x);
    return !line || !target ? false : select(target.blockId, target.offset, false, sideOf(line, target));
  }
  function placeForMenu(event) {
    if (event.target instanceof Element && event.target.closest('[data-read-only="true"]')) return;
    let target = hit(event), view = getView();
    if (!target || !view || view.isDestroyed) return;
    let at = position(target.blockId, target.offset), { from, to, empty } = view.state.selection;
    at === void 0 || !empty && at >= from && at <= to || select(target.blockId, target.offset, false, target.affinity);
  }
  function extendAt(x, y) {
    let view = getView();
    if (!view || view.isDestroyed) return;
    index.update(view.state.doc);
    let cell = pages.getRootNode().elementFromPoint?.(x, y)?.closest(".dve-print-cell"), line = index.nearest(x, y, cell && pages.contains(cell) ? cell : void 0);
    if (!line) return;
    let target = resolveHit(line, x);
    target && select(target.blockId, target.offset, true, sideOf(line, target));
  }
  function move(event) {
    dragging && (extendAt(event.clientX, event.clientY), dragScroll.update(event.clientX, event.clientY));
  }
  function up() {
    dragging && (skipScroll = true), dragging = false, dragScroll.stop(), window.removeEventListener("pointermove", move), window.removeEventListener("pointerup", up), window.removeEventListener("pointercancel", up), window.removeEventListener("blur", up);
  }
  return pages.addEventListener(
    "pointerdown",
    (event) => {
      if (active2 && event.button === 2) return placeForMenu(event);
      if (!active2 || event.button !== 0) return;
      if (event.target instanceof Element && event.target.closest('[data-read-only="true"]')) {
        getView()?.dom.blur();
        return;
      }
      let view = getView();
      if (view && selectInlineObject(view, event.target, position)) {
        event.preventDefault(), refresh();
        return;
      }
      let target = hit(event), at = target ? position(target.blockId, target.offset) : void 0;
      if (view && at !== void 0 && (event.ctrlKey || event.metaKey) && followLinkAt(view, at)) {
        event.preventDefault();
        return;
      }
      !target || !select(target.blockId, target.offset, event.shiftKey, target.affinity) || (event.preventDefault(), dragging = true, window.addEventListener("pointermove", move), window.addEventListener("pointerup", up), window.addEventListener("pointercancel", up), window.addEventListener("blur", up), dragScroll.update(event.clientX, event.clientY));
    },
    { signal: listeners.signal }
  ), paper.addEventListener(
    "keydown",
    printKeyboardNavigation({
      active: () => active2,
      getView,
      index,
      position,
      select,
      resolveHit,
      scrollContainer,
      affinity: () => currentHead() === affinityHead ? affinity : "downstream"
    }),
    { capture: true, signal: listeners.signal }
  ), pages.addEventListener(
    "dblclick",
    (event) => {
      if (!active2 || !(event.target instanceof Element)) return;
      let target = resolveHit(event.target, event.clientX), view = getView(), pos = target ? position(target.blockId, target.offset) : void 0;
      if (!view || pos === void 0) return;
      let resolved = view.state.doc.resolve(pos), text = resolved.parent.textBetween(0, resolved.parent.content.size, "", "\uFFFC"), word = [...new Intl.Segmenter(void 0, { granularity: "word" }).segment(text)].find(
        (part) => part.isWordLike && resolved.parentOffset >= part.index && resolved.parentOffset <= part.index + part.segment.length
      );
      word && (view.dispatch(
        view.state.tr.setSelection(
          TextSelection.create(
            view.state.doc,
            resolved.start() + word.index,
            resolved.start() + word.index + word.segment.length
          )
        )
      ), view.focus(), refresh(), event.preventDefault());
    },
    { signal: listeners.signal }
  ), paper.addEventListener("focusin", refresh, { signal: listeners.signal }), paper.addEventListener("focusout", refresh, { signal: listeners.signal }), paper.addEventListener("compositionend", refresh, { signal: listeners.signal }), {
    setActive(value) {
      if (!destroyed) {
        if (active2 = value, paper.classList.toggle("dve-print-input", value), !value) {
          up(), paper.style.translate = "", nativeX = 0, nativeY = 0, overlay.remove();
          let view = getView();
          view?.dom.dataset.printTabstop && (view.dom.removeAttribute("tabindex"), delete view.dom.dataset.printTabstop);
        }
        refresh();
      }
    },
    destroy() {
      destroyed || (this.setActive(false), destroyed = true, frame !== void 0 && cancelAnimationFrame(frame), frame = void 0, up(), listeners.abort(), index.clear(), dragScroll.destroy(), previousDoc = void 0);
    },
    refresh,
    select,
    selectNearest,
    reveal(from, to) {
      let view = getView();
      if (destroyed || !active2 || !view || view.isDestroyed) return false;
      index.update(view.state.doc);
      let [first] = index.between(from, to);
      return first && ensureBlock?.(first.id, Math.max(0, from - first.start)), index.update(view.state.doc), flashRects(pages, rangeRects(from, to));
    }
  };
}
var readsOnly = (core) => {
  let restriction = editRestrictionOf(core.model.protection);
  return restriction === "readOnly" || restriction === "comments";
};
function editableControlShading(core) {
  let last;
  return () => {
    let doc = core.view?.state.doc;
    return !doc || !core.highlightEditableControls || !core.canEditBody() || readsOnly(core) ? [] : (last?.doc !== doc && (last = {
      doc,
      ranges: editableControlRanges(doc).map((range) => ({
        ...range,
        className: "dve-print-editable-control"
      }))
    }), last.ranges);
  };
}
function fieldShading(core) {
  let last;
  return () => {
    let state = core.view?.state, mode = core.fieldShading;
    if (!state || mode === "never") return [];
    let { from, to } = state.selection, key3 = mode === "selected" ? `${mode}:${from}:${to}` : mode;
    return (last?.doc !== state.doc || last.key !== key3) && (last = {
      doc: state.doc,
      key: key3,
      ranges: fieldShadingRanges(state.doc, mode, { from, to }).map((range) => ({
        ...range,
        className: "dve-print-field-shading"
      }))
    }), last.ranges;
  };
}
function decorationShading(core) {
  let last;
  return () => {
    let doc = core.view?.state.doc, { decorations: decorations2 } = core;
    return !doc || !decorations2.length ? [] : ((last?.doc !== doc || last.decorations !== decorations2) && (last = {
      doc,
      decorations: decorations2,
      ranges: decorationRanges(doc, decorations2).map(({ className, ...range }) => ({
        ...range,
        className: `dve-print-decoration ${className}`,
        part: className
      }))
    }), last.ranges);
  };
}
var EDITING = "dve-print-note-editing";
function paragraphIds(blocks) {
  return blocks.flatMap(
    (block) => block.type === "paragraph" ? [block.id] : block.rows.flatMap((row3) => row3.flatMap((cell) => paragraphIds(cell.paragraphs)))
  );
}
function noteParagraphs(model) {
  let map = /* @__PURE__ */ new Map(), add = (kind, notes) => {
    for (let note of notes ?? []) {
      let ids = paragraphIds(note.blocks);
      for (let id of ids) map.set(id, { kind, id: note.id, firstId: ids[0] ?? "" });
    }
  };
  return add("footnote", model.footnotes), add("endnote", model.endnotes), map;
}
function referenceUnder(view, target) {
  let fragment = target.closest("span[data-source-start]"), line = fragment?.closest(".dve-print-line[data-block-id]");
  if (!fragment || !line || line.closest(".dve-print-footnotes")) return;
  let start2 = Number(fragment.dataset.sourceStart), found;
  return view.state.doc.descendants((node) => found ? false : node.type.name !== "paragraph" ? true : (String(node.attrs.id) === line.dataset.blockId && node.forEach((child, offset) => {
    offset === start2 && child.type.name === "noteReference" && (found = {
      kind: child.attrs.kind === "endnote" ? "endnote" : "footnote",
      id: child.attrs.id
    });
  }), false)), found;
}
function referencePosition(view, ref) {
  let found;
  return view.state.doc.descendants((node, pos) => found ? false : node.type.name !== "paragraph" ? true : (node.forEach((child, offset) => {
    !found && child.type.name === "noteReference" && child.attrs.id === ref.id && (child.attrs.kind === "endnote" ? "endnote" : "footnote") === ref.kind && (found = {
      pos: pos + 1 + offset + child.nodeSize,
      blockId: String(node.attrs.id),
      offset: offset + child.nodeSize
    });
  }), false)), found;
}
function attachPrintNoteEditing(host) {
  let controller = new AbortController(), editing, noteElements = (ref) => {
    if (ref.kind === "footnote") {
      let all = [
        ...host.pages.querySelectorAll(".dve-print-footnote[data-note-id]")
      ].filter((element) => element.dataset.noteId === ref.id), container2 = all.find((element) => !element.dataset.continued) ?? all[0];
      return container2 ? { container: container2, rest: all.filter((element) => element !== container2) } : void 0;
    }
    let ids = new Set(
      [...noteParagraphs(host.model())].filter(([, note]) => note.id === ref.id).map(([id]) => id)
    ), blocks = [...host.pages.querySelectorAll(".dve-print-line[data-block-id]")].filter((line) => ids.has(line.dataset.blockId)).map((line) => line.closest(".dve-print-block")).filter(
      (block, index, list) => !!block && list.indexOf(block) === index
    ), [container, ...rest] = blocks;
    return container ? { container, rest } : void 0;
  }, finish = () => {
    if (editing) {
      for (let element of editing.hidden) element.style.visibility = "";
      editing = void 0, host.pages.classList.remove(EDITING), host.holdLayout(false), host.view()?.focus();
    }
  }, open2 = (ref, at) => {
    host.showBlock(ref.firstId, 0);
    let elements = noteElements(ref);
    if (!elements) return false;
    let { container, rest } = elements, label = container.querySelector(".dve-print-line span")?.textContent ?? "", page = Number(container.closest(".dve-print-page")?.dataset.pageIndex);
    host.holdLayout(true, Number.isFinite(page) ? page : void 0);
    for (let element of rest) element.style.visibility = "hidden";
    if (!host.parts.editNoteOnPage({
      container,
      kind: ref.kind,
      id: ref.id,
      opened(view) {
        if (!at) {
          view.dispatch(view.state.tr.setSelection(TextSelection.atEnd(view.state.doc)));
          return;
        }
        let hit = view.posAtCoords({ left: at.x, top: at.y });
        view.dispatch(
          view.state.tr.setSelection(
            hit ? TextSelection.near(view.state.doc.resolve(hit.pos)) : TextSelection.atEnd(view.state.doc)
          )
        );
      },
      closed: finish
    })) {
      for (let element of rest) element.style.visibility = "";
      return host.holdLayout(false), false;
    }
    if (label && !container.querySelector(".dve-print-note-label")) {
      let sup = document.createElement("sup");
      sup.className = "dve-print-note-label", sup.textContent = label, container.prepend(sup);
    }
    return editing = { container, hidden: rest }, container.classList.add("dve-print-note-container"), host.pages.classList.add(EDITING), true;
  }, noteAt = (target) => {
    let line = target.closest(".dve-print-line[data-block-id]");
    return line ? noteParagraphs(host.model()).get(line.dataset.blockId) : void 0;
  }, isMark = (target, ref) => {
    let fragment = target.closest("span[data-source-start]"), line = fragment?.closest(".dve-print-line[data-block-id]");
    if (!fragment || !line || line.dataset.blockId !== ref.firstId) return false;
    let first = (ref.kind === "footnote" ? host.model().footnotes : host.model().endnotes)?.find(
      (item) => item.id === ref.id
    )?.blocks[0];
    return first?.type === "paragraph" && !!first.runs[0]?.noteMark && line.dataset.sourceStart === "0" && fragment.dataset.sourceStart === "0" && fragment === line.querySelector("span[data-source-start]");
  };
  return host.pages.addEventListener(
    "pointerdown",
    (event) => {
      if (!host.printActive() || event.button !== 0 || !(event.target instanceof Element) || editing?.container.contains(event.target)) return;
      let ref = noteAt(event.target), press = { x: event.clientX, y: event.clientY }, onMark = ref ? isMark(event.target, ref) : false;
      editing && host.parts.closeOpenStory(), !(!ref || onMark) && open2(ref, press) && (event.preventDefault(), event.stopImmediatePropagation());
    },
    { capture: true, signal: controller.signal }
  ), host.pages.addEventListener(
    "dblclick",
    (event) => {
      if (!host.printActive() || !(event.target instanceof Element)) return;
      let view = host.view();
      if (!view) return;
      let ref = noteAt(event.target);
      if (ref) {
        if (!isMark(event.target, ref)) return;
        let reference = referencePosition(view, ref);
        if (!reference) return;
        editing && host.parts.closeOpenStory(), host.showBlock(reference.blockId, reference.offset), view.dispatch(
          view.state.tr.setSelection(TextSelection.create(view.state.doc, reference.pos))
        ), view.focus(), event.preventDefault(), event.stopPropagation();
        return;
      }
      let target = referenceUnder(view, event.target);
      if (!target) return;
      let first = [...noteParagraphs(host.model())].find(
        ([, item]) => item.kind === target.kind && item.id === target.id
      )?.[1];
      first && (editing && host.parts.closeOpenStory(), open2(first) && (event.preventDefault(), event.stopPropagation()));
    },
    { capture: true, signal: controller.signal }
  ), () => {
    controller.abort(), editing && host.parts.closeOpenStory();
  };
}

// src/docx/print-float-text.ts
function editShapeText(view, element, lines, onClose) {
  let sheet = element.closest(".dve-print-page");
  if (!sheet || !view.editable) return;
  let field2 = document.createElement("textarea");
  field2.className = "dve-print-float-text", field2.setAttribute("aria-label", "Shape text"), field2.value = lines.join(`
`), Object.assign(field2.style, {
    left: element.style.left,
    top: element.style.top,
    width: element.style.width,
    height: element.style.height
  });
  let open2 = true, close2 = (apply) => {
    if (!open2) return;
    open2 = false;
    let value = field2.value;
    field2.remove(), apply && value !== lines.join(`
`) && setShapeText(view, value.split(/\r\n|\r|\n/)), onClose(), view.isDestroyed || view.focus();
  };
  return field2.addEventListener("keydown", (event) => {
    event.stopPropagation(), event.key === "Escape" ? (event.preventDefault(), close2(false)) : event.key === "Enter" && (event.ctrlKey || event.metaKey) && (event.preventDefault(), close2(true));
  }), field2.addEventListener("pointerdown", (event) => event.stopPropagation()), field2.addEventListener("blur", () => close2(true)), sheet.append(field2), field2.focus(), field2.setSelectionRange(field2.value.length, field2.value.length), () => close2(true);
}

// src/docx/print-float-geometry.ts
var FLOAT_HANDLES = ["nw", "n", "ne", "e", "se", "s", "sw", "w"];
function resizeBox(start2, handle, dx, dy, lockAspect, rotation = 0) {
  let radians = rotation * (Math.PI / 180), cos = Math.cos(radians), sin = Math.sin(radians), localX = dx * cos + dy * sin, localY = dy * cos - dx * sin, sx = handle.includes("e") ? 1 : handle.includes("w") ? -1 : 0, sy = handle.includes("s") ? 1 : handle.includes("n") ? -1 : 0, width = start2.width + sx * localX, height = start2.height + sy * localY;
  if (lockAspect && sx !== 0 && sy !== 0) {
    let floor = Math.max(16 / start2.width, 16 / start2.height), scale = Math.max(floor, (width / start2.width + height / start2.height) / 2);
    width = start2.width * scale, height = start2.height * scale;
  }
  width = Math.max(16, width), height = Math.max(16, height);
  let centerX = sx < 0 ? (start2.width - width) / 2 : (width - start2.width) / 2, centerY = sy < 0 ? (start2.height - height) / 2 : (height - start2.height) / 2;
  return {
    x: start2.x + (start2.width - width) / 2 + centerX * cos - centerY * sin,
    y: start2.y + (start2.height - height) / 2 + centerX * sin + centerY * cos,
    width,
    height
  };
}
function moveBox(start2, dx, dy) {
  return { ...start2, x: start2.x + dx, y: start2.y + dy };
}
function placementAt(placement, box, origin) {
  let { align: _align, alignV: _alignV, ...rest } = placement ?? { wrap: "none" };
  return {
    ...rest,
    offsetXPx: Math.round(box.x - origin.x),
    offsetYPx: Math.round(box.y - origin.y)
  };
}

// src/docx/print-float-selection.ts
function drawingRotation(node) {
  let shape = shapeSpecOf(node);
  if (shape) return shape.rotation ?? 0;
  try {
    let rotation = JSON.parse(String(node.attrs.transform))?.rotation;
    return typeof rotation == "number" && Number.isFinite(rotation) ? rotation : 0;
  } catch {
    return 0;
  }
}
function attachPrintFloatSelection(host) {
  let controller = new AbortController(), frame, extraFrames = [], frameFor, redraw, closeText;
  function editText(located, element) {
    let view = host.view(), spec = shapeSpecOf(located.node);
    !view || !spec?.textEditable || !spec.editable || !view.editable || (closeText?.(), closeText = editShapeText(view, element, spec.text ?? [], () => {
      closeText = void 0;
    }));
  }
  let floatElement = (blockId, index) => [...host.pages.querySelectorAll(".dve-print-float[data-block-id]")].find(
    (element) => element.dataset.blockId === blockId && element.dataset.floatIndex === String(index)
  ), scaleOf2 = (sheet) => (sheet.offsetWidth ? sheet.getBoundingClientRect().width / sheet.offsetWidth : 1) || 1, originOf = (element) => ({
    x: number(element.dataset.originX),
    y: number(element.dataset.originY)
  });
  function clearFrame() {
    frame?.remove();
    for (let extra of extraFrames.splice(0)) extra.remove();
    frame = void 0, frameFor = void 0;
  }
  function draw() {
    redraw = void 0, clearFrame();
    let view = host.view();
    if (!host.printActive() || !view || view.isDestroyed) return;
    let selected = selectedFloat(view.state), element = selected && floatElement(selected.blockId, selected.index), sheet = element?.closest(".dve-print-page");
    if (!selected || !element || !sheet) return;
    frame = document.createElement("div"), frame.className = "dve-print-float-frame", frame.setAttribute("aria-hidden", "true");
    let rotation = drawingRotation(selected.node), cursorOffset = Math.round(rotation / 45);
    for (let [index, handle] of FLOAT_HANDLES.entries()) {
      let grip = document.createElement("span");
      grip.className = "dve-print-float-handle", grip.dataset.floatHandle = handle, grip.style.cursor = CURSORS[FLOAT_HANDLES[(index + cursorOffset + 8) % 8] ?? handle], frame.append(grip);
    }
    place(frame, boxOf(element)), rotation && (frame.style.rotate = `${rotation}deg`), frameFor = element, sheet.append(frame);
    for (let pos of drawingPositions(view.state)) {
      if (pos === selected?.pos) continue;
      let other = selectedFloat({
        selection: NodeSelection.create(view.state.doc, pos),
        doc: view.state.doc
      }), matching = other && floatElement(other.blockId, other.index), page = matching?.closest(".dve-print-page");
      if (!other || !matching || !page) continue;
      let extra = document.createElement("div");
      extra.className = "dve-print-float-frame dve-print-float-frame-secondary", extra.setAttribute("aria-hidden", "true"), place(extra, boxOf(matching));
      let angle = drawingRotation(other.node);
      angle && (extra.style.rotate = `${angle}deg`), page.append(extra), extraFrames.push(extra);
    }
  }
  function schedule() {
    redraw === void 0 && (redraw = requestAnimationFrame(draw));
  }
  function drawNow() {
    redraw !== void 0 && cancelAnimationFrame(redraw), draw();
  }
  function floatAt(x, y) {
    let inside = (element) => {
      let rect = element.getBoundingClientRect();
      return x >= rect.left && x <= rect.right && y >= rect.top && y <= rect.bottom;
    }, floats = [
      ...host.pages.querySelectorAll(".dve-print-float[data-block-id]")
    ].reverse(), front = floats.find(
      (element) => !element.classList.contains("dve-print-float-behind") && inside(element)
    );
    if (front) return front;
    if (!host.pages.getRootNode().elementFromPoint?.(x, y)?.closest(".dve-print-line"))
      return floats.find((element) => inside(element));
  }
  function commit(located, box, origin) {
    let view = host.view();
    if (!view || view.isDestroyed || !view.editable) return;
    let current2 = view.state.doc.nodeAt(located.pos);
    if (!current2 || !isFloat(current2) || isShapeFloat(current2) && !shapeSpecOf(current2)?.editable) return;
    let placement = placementAt(parsePlacement(current2.attrs.placement), box, origin), tr = view.state.tr.setNodeMarkup(located.pos, void 0, {
      ...current2.attrs,
      widthPx: Math.round(box.width),
      heightPx: Math.round(box.height),
      placement: JSON.stringify(placement)
    });
    tr.setSelection(NodeSelection.create(tr.doc, located.pos)), view.dispatch(tr);
  }
  function select(element, extend = false) {
    let view = host.view(), blockId = element.dataset.blockId;
    if (!view || !blockId) return;
    let located = locateFloat(view.state.doc, blockId, Number(element.dataset.floatIndex));
    if (!located) return;
    let current2 = selectedFloat(view.state);
    return isArrangeDrawing(located.node) && (extend || current2?.pos !== located.pos || drawingPositions(view.state).length > 1) ? selectDrawing(view, located.pos, extend) : current2?.pos !== located.pos && view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, located.pos))), view.focus(), located;
  }
  function drag(event, located, element, handle, wasSelected) {
    let view = host.view(), sheet = element.closest(".dve-print-page");
    if (!view?.editable || !sheet) return;
    let reopen = !handle && wasSelected && !!shapeSpecOf(located.node)?.text?.some(Boolean), scale = scaleOf2(sheet), start2 = boxOf(element), rotation = drawingRotation(located.node), origin = originOf(element), lockAspect = !isShapeFloat(located.node) && !located.node.attrs.unsupported, box = start2, moved = false, move = (moveEvent) => {
      let dx = (moveEvent.clientX - event.clientX) / scale, dy = (moveEvent.clientY - event.clientY) / scale;
      !moved && Math.hypot(dx, dy) < 3 || (moved = true, box = handle ? resizeBox(start2, handle, dx, dy, lockAspect, rotation) : moveBox(start2, dx, dy), place(element, box), frame && place(frame, box));
    }, finish = () => {
      window.removeEventListener("pointermove", move), window.removeEventListener("pointerup", finish), window.removeEventListener("pointercancel", finish), moved ? commit(located, box, origin) : reopen && editText(located, element);
    };
    window.addEventListener("pointermove", move), window.addEventListener("pointerup", finish), window.addEventListener("pointercancel", finish);
  }
  host.pages.addEventListener(
    "pointerdown",
    (event) => {
      if (!host.printActive() || event.button !== 0 || !(event.target instanceof Element) || host.pages.classList.contains("dve-print-story-editing")) return;
      let grip = event.target.closest("[data-float-handle]"), element = grip ? frameFor : floatAt(event.clientX, event.clientY);
      if (!element) return;
      closeText?.();
      let view = host.view(), before = view && selectedFloat(view.state), extend = !grip && extendsDrawingSelection(event), located = select(element, extend);
      located && (event.preventDefault(), event.stopImmediatePropagation(), !extend && drag(
        event,
        located,
        element,
        grip?.dataset.floatHandle,
        before?.pos === located.pos
      ));
    },
    { capture: true, signal: controller.signal }
  ), host.pages.addEventListener(
    "dblclick",
    (event) => {
      if (!host.printActive() || !host.view()) return;
      let element = floatAt(event.clientX, event.clientY), located = element && select(element);
      !element || !located || !isShapeFloat(located.node) || (event.preventDefault(), event.stopImmediatePropagation(), editText(located, element));
    },
    { capture: true, signal: controller.signal }
  ), host.paper.addEventListener(
    "keydown",
    (event) => {
      let view = host.view();
      if (!host.printActive() || !view || event.isComposing) return;
      let located = selectedFloat(view.state);
      if (!located) return;
      if (event.key === "Escape") {
        let end3 = located.pos + located.node.nodeSize;
        view.dispatch(view.state.tr.setSelection(Selection.near(view.state.doc.resolve(end3), 1))), event.preventDefault(), event.stopImmediatePropagation();
        return;
      }
      let step = event.ctrlKey ? 1 : 6, move = {
        ArrowLeft: [-step, 0],
        ArrowRight: [step, 0],
        ArrowUp: [0, -step],
        ArrowDown: [0, step]
      }[event.key];
      if (!move || event.altKey || event.metaKey || event.shiftKey) return;
      event.preventDefault(), event.stopImmediatePropagation();
      let element = floatElement(located.blockId, located.index);
      if (!element || !view.editable) return;
      let box = moveBox(boxOf(element), move[0], move[1]);
      place(element, box), frame && place(frame, box), commit(located, box, originOf(element));
    },
    { capture: true, signal: controller.signal }
  );
  let relayout = new MutationObserver(drawNow);
  relayout.observe(host.pages, { childList: true });
  let remount = new MutationObserver(drawNow);
  return remount.observe(host.pages, {
    attributes: true,
    attributeFilter: ["data-render-version"],
    subtree: true
  }), {
    refresh: schedule,
    destroy() {
      controller.abort(), closeText?.(), relayout.disconnect(), remount.disconnect(), redraw !== void 0 && cancelAnimationFrame(redraw), clearFrame();
    }
  };
}

// src/docx/print-story-editing.ts
var EDITING2 = "dve-print-story-editing", isPages = (node) => node instanceof HTMLElement && (node.classList.contains("dve-print-pages") || node.classList.contains("dve-print-page"));
function areaAt(sheet, clientY) {
  let rect = sheet.getBoundingClientRect(), scale = (sheet.offsetHeight ? rect.height / sheet.offsetHeight : 1) || 1, y = (clientY - rect.top) / scale, header = sheet.querySelector(":scope > .dve-print-header"), footer = sheet.querySelector(":scope > .dve-print-footer"), headerBottom = header ? (header.getBoundingClientRect().bottom - rect.top) / scale : 0;
  if (y < Math.max(Number(sheet.dataset.marginTop), headerBottom))
    return { kind: "headers", element: header };
  let footerTop = footer ? (footer.getBoundingClientRect().top - rect.top) / scale : 1 / 0;
  if (y > Math.min(sheet.offsetHeight - Number(sheet.dataset.marginBottom), footerTop))
    return { kind: "footers", element: footer };
}
function attachPrintStoryEditing(host) {
  let controller = new AbortController(), editing, cues, finish = () => {
    editing = void 0, cues?.disconnect(), cues = void 0, removeStoryCues(host.pages), host.pages.classList.remove(EDITING2), host.holdLayout(false);
  }, showCues = (open2) => {
    let sync = () => {
      if (!host.pages.classList.contains(HEADER_FOOTER_CUES)) {
        removeStoryCues(host.pages);
        return;
      }
      let model = host.model(), locale = host.locale?.() ?? "en";
      for (let sheet of host.pages.querySelectorAll(".dve-print-page"))
        addStoryCues(sheet, model, locale, open2);
    };
    sync(), cues = new MutationObserver((records) => {
      records.some(
        ({ type, target }) => type === "attributes" ? target === host.pages : isPages(target)
      ) && sync();
    }), cues.observe(host.pages, {
      childList: true,
      subtree: true,
      attributes: true,
      attributeFilter: ["class"]
    });
  };
  return host.pages.addEventListener(
    "dblclick",
    (event) => {
      if (!host.printActive() || !(event.target instanceof Element)) return;
      if (editing) {
        event.target.closest(".dve-header-footer-editing") || (host.parts.closeOpenStory(), event.stopPropagation(), event.preventDefault());
        return;
      }
      let sheet = event.target.closest(".dve-print-page");
      if (!sheet?.dataset.sectionIndex) return;
      let area = areaAt(sheet, event.clientY);
      if (!area) return;
      let sectionIndex = Number(sheet.dataset.sectionIndex), slot2 = sheet.dataset.headerFooterSlot ?? "default", model = host.model(), blocks = effectiveHeaderFooter(model, sectionIndex, area.kind, slot2)?.blocks ?? [
        { type: "paragraph", id: newHeaderFooterId(), runs: [] }
      ], kind = area.kind === "headers" ? "header" : "footer", container = area.element;
      container || (container = headerFooterElement(kind), container.style.left = `${sheet.dataset.marginLeft}px`, container.style.right = `${sheet.dataset.marginRight}px`, container.style[kind === "header" ? "top" : "bottom"] = `${sheet.dataset[kind === "header" ? "headerDistance" : "footerDistance"]}px`, sheet.append(container)), host.holdLayout(true, Number(sheet.dataset.pageIndex));
      let target = container;
      if (!host.parts.editOnPage({
        container: target,
        kind: area.kind,
        slot: slot2,
        sectionIndex,
        blocks,
        closed: finish
      })) {
        host.holdLayout(false), area.element || target.remove();
        return;
      }
      editing = target, host.pages.classList.add(EDITING2), showCues({ sheet, kind: area.kind }), event.preventDefault(), event.stopPropagation();
    },
    { capture: true, signal: controller.signal }
  ), host.pages.addEventListener(
    "pointerdown",
    (event) => {
      !editing || !(event.target instanceof Element) || event.target.closest(".dve-header-footer-editing") || (event.preventDefault(), event.stopImmediatePropagation());
    },
    { capture: true, signal: controller.signal }
  ), () => {
    controller.abort(), editing && host.parts.closeOpenStory();
  };
}
function moveCursorToBlock(view, blockId, offset) {
  let target;
  if (view.state.doc.descendants((node, pos) => target ? false : node.type.name === "paragraph" && node.attrs.id === blockId ? (target = { pos: pos + 1, size: node.content.size }, false) : true), !target) return false;
  let clamped = Math.max(0, Math.min(offset, target.size)), selection = TextSelection.near(view.state.doc.resolve(target.pos + clamped));
  return view.dispatch(view.state.tr.setSelection(selection)), view.focus(), true;
}

// src/docx/comments-panel.ts
function wordCommentThreads(comments) {
  let entry = (comment) => ({
    id: comment.id,
    author: comment.author,
    text: comment.text,
    ...comment.textReadOnly || comment.contentXml ? { textReadOnly: true } : {},
    ...comment.displayRuns && { displayRuns: comment.displayRuns },
    ...comment.initials ? { initials: comment.initials } : {},
    ...comment.date ? { created: comment.date } : {}
  });
  return comments.filter((comment) => !comment.parentId).map((comment) => ({
    id: comment.id,
    resolved: !!comment.resolved,
    comments: [
      entry(comment),
      ...comments.filter((reply) => reply.parentId === comment.id).map(entry)
    ]
  }));
}
function labels(locale) {
  let t = (key3) => translate(locale, key3);
  return {
    heading: t("Comments"),
    list: t("Comments"),
    close: t("Close comments"),
    newComment: t("New comment"),
    add: t("Add comment"),
    reply: t("Reply"),
    edit: t("Edit comment"),
    save: t("Save"),
    cancel: t("Cancel"),
    editConflict: t("This comment changed. Copy your draft before cancelling."),
    resolve: t("Resolve"),
    reopen: t("Reopen"),
    resolved: t("Resolved"),
    delete: t("Delete"),
    empty: t("No comments")
  };
}
var detail = (event) => event.detail;
function createCommentsPanel(options) {
  let locale = "en";
  defineCommentsPane();
  let panel = document.createElement("office-ui-comments-pane");
  panel.className = "dve-comments-panel", panel.setAttribute("role", "complementary"), panel.setAttribute("aria-label", translate(locale, "Comments")), panel.hidden = true, panel.closable = true, panel.classNames = { thread: "dve-comment-card", comment: "dve-comment-thread" }, panel.labels = labels(locale), panel.addEventListener("comment-add", (event) => {
    options.onAdd(detail(event).text), refresh();
  }), panel.addEventListener(
    "comment-reply",
    (event) => options.onReply(detail(event).threadId, detail(event).text)
  ), panel.addEventListener("comment-edit", (event) => {
    let { commentId, threadId, text } = detail(event), comment = panel.threads.find((item) => item.id === threadId)?.comments.find((item) => item.id === commentId);
    comment && !comment.textReadOnly && comment.author === panel.currentAuthor && options.onEdit?.(comment.id, comment.text, text);
  }), panel.addEventListener(
    "thread-resolve",
    (event) => options.onResolve(detail(event).threadId, true)
  ), panel.addEventListener(
    "thread-reopen",
    (event) => options.onResolve(detail(event).threadId, false)
  ), panel.addEventListener("comment-delete", (event) => options.onDelete(detail(event).commentId)), panel.addEventListener("thread-select", (event) => options.onSelect?.(detail(event).threadId)), panel.addEventListener("comments-close", () => close2());
  let isOpen = false;
  function close2() {
    isOpen = false, panel.hidden = true, options.onClose?.();
  }
  function refresh() {
    panel.readOnly = !(options.canEdit?.() ?? true), panel.currentAuthor = options.onEdit ? options.currentAuthor?.() ?? null : null, panel.addDisabled = !options.canAdd(), panel.canResolve = options.canResolve ? (thread) => options.canResolve(thread.id) : null, panel.canDelete = options.canDelete ? (_thread, comment) => options.canDelete(comment.id) : null, panel.activeThreadId = options.activeId?.() ?? null, panel.threads = wordCommentThreads(options.getModel().comments ?? []);
  }
  return refresh(), {
    element: panel,
    get isOpen() {
      return isOpen;
    },
    open(compose) {
      isOpen = true, panel.hidden = false, refresh(), compose && panel.focusComposer();
    },
    close: close2,
    refresh,
    setLocale(value) {
      locale = normalizeEditorLocale(value), panel.setAttribute("aria-label", translate(locale, "Comments")), panel.labels = labels(locale), panel.locale = locale, refresh();
    }
  };
}

// src/docx/review-controller.ts
var ReviewController = class {
  constructor(host) {
    this.host = host;
    this.commentsPanel = createCommentsPanel({
      getModel: () => host.getModel(),
      canEdit: () => host.canEditComments(),
      currentAuthor: () => host.getReviewAuthor(),
      onEdit: (id, previous, text) => {
        if (!host.canEditComments()) return;
        let author = host.getReviewAuthor(), yjs = host.getYjs();
        if (yjs) {
          yjs.comments.edit(id, author, previous, text);
          return;
        }
        let comments = host.getModel().comments ?? [], current2 = comments.find((entry) => entry.id === id), next = current2 && editCommentText(current2, author, previous, text);
        next && this.updateComments(comments.map((entry) => entry === current2 ? next : entry));
      },
      canResolve: (id) => this.mayResolve(id),
      canDelete: (id) => this.mayDelete(id),
      canAdd: () => {
        let view = host.getView();
        return host.canEditComments() && view?.editable === true;
      },
      activeId: () => {
        let view = host.getView();
        return view ? commentIdsAtSelection(view)[0] : void 0;
      },
      onSelect: (id) => this.goToAnchor(id),
      onAdd: (text) => this.addComment(text),
      onReply: (parentId, text) => {
        if (!host.canEditComments()) return;
        let yjs = host.getYjs();
        if (yjs) {
          yjs.comments.reply(parentId, host.getReviewAuthor(), text, host.getCollaborationIds());
          return;
        }
        this.updateComments(
          replyToComment(
            host.getModel().comments ?? [],
            parentId,
            host.getReviewAuthor(),
            text,
            host.getCollaborationIds()
          )
        );
      },
      onResolve: (id, resolved) => {
        if (!host.canEditComments() || !this.mayResolve(id)) return;
        let yjs = host.getYjs();
        if (yjs) {
          yjs.comments.resolve(id, resolved);
          return;
        }
        this.updateComments(resolveComment(host.getModel().comments ?? [], id, resolved));
      },
      onDelete: (id) => this.deleteById(id),
      onClose: () => host.getView()?.focus()
    });
  }
  host;
  commentsPanel;
  get commentsOpen() {
    return this.commentsPanel.isOpen;
  }
  setLocale(locale) {
    this.commentsPanel.setLocale(locale);
  }
  /**
   * Find's way to a comment: the caret goes to its thread's anchored text, so the Comments pane,
   * opened, marks that thread.
   */
  showComment(id) {
    let comment = (this.host.getModel().comments ?? []).find((entry) => entry.id === id);
    this.goToAnchor(comment?.parentId ?? id), this.commentsPanel.open(), this.host.refresh();
  }
  /** Moves the caret to the start of a thread's anchored text (the pane keeps focus). */
  goToAnchor(id) {
    let view = this.host.getView(), anchor = view && commentAnchors(view).find((item) => item.id === id);
    !view || !anchor || view.dispatch(
      view.state.tr.setSelection(TextSelection.create(view.state.doc, anchor.from)).scrollIntoView()
    );
  }
  author(id) {
    return (this.host.getModel().comments ?? []).find((comment) => comment.id === id)?.author;
  }
  /** Whether `customization.comments.resolve` lets the current author resolve thread `id`. */
  mayResolve(id) {
    let rule = this.host.getCommentPolicy?.().resolve ?? "any";
    return commentRuleAllows(rule, this.author(id), this.host.getReviewAuthor());
  }
  /** Whether `customization.comments.delete` lets the current author delete comment `id`. */
  mayDelete(id) {
    let rule = this.host.getCommentPolicy?.().delete ?? "any";
    return commentRuleAllows(rule, this.author(id), this.host.getReviewAuthor());
  }
  /**
   * Disables Review > Delete Comment when `customization.comments.delete` refuses the comment it
   * would delete (the first one at the selection). Runs after `refreshEditorControls`, which only
   * knows whether a comment is there.
   */
  syncCommentControls(toolbar) {
    let view = this.host.getView(), id = view && commentIdsAtSelection(view)[0];
    if (id === void 0 || this.mayDelete(id)) return;
    let button2 = findLocalizedControl(toolbar, "Delete comment");
    button2 && (button2.disabled = true);
  }
  /** Removes a comment, its replies and its anchored range in one go. */
  deleteById(id) {
    if (!this.host.canEditComments() || !this.mayDelete(id)) return;
    let view = this.host.getView(), yjs = this.host.getYjs();
    if (yjs) {
      view && yjs.comments.delete(view, id);
      return;
    }
    view && removeCommentThread(view, id) || (view && removeCommentAnchor(view, id), this.updateComments(deleteComment(this.host.getModel().comments ?? [], id)));
  }
  updateComments(next) {
    let view = this.host.getView();
    view && updateCommentThreads(view, next) || (this.host.setModel({ ...this.host.getModel(), comments: next }), this.host.notifyChange(), this.host.refresh());
  }
  addComment(text) {
    if (!this.host.canEditComments()) return;
    let view = this.host.getView();
    if (!view) return;
    let yjs = this.host.getYjs();
    if (yjs) {
      yjs.comments.add(view, this.host.getReviewAuthor(), text, this.host.getCollaborationIds());
      return;
    }
    let comment = addComment(
      view,
      this.host.getReviewAuthor(),
      text,
      this.host.getCollaborationIds()
    );
    comment && commentThreadsFromDoc(view.state.doc) === void 0 && this.updateComments([...this.host.getModel().comments ?? [], comment]);
  }
  handleReview(key3) {
    if (forcesTrackChanges(this.host.getModel().protection) && key3 !== "previous" && key3 !== "next")
      return;
    if (key3 === "trackChanges") {
      let view2 = this.host.getView();
      view2 && toggleTrackChanges(view2.state, view2.dispatch, view2);
      return;
    }
    let view = this.host.getView();
    if (!view) return;
    let one = (mode) => (view2) => this.resolveOne(view2, mode), all = (mode, filter) => (view2) => this.resolveAll(view2, mode, filter);
    ({
      acceptOne: one("accept"),
      rejectOne: one("reject"),
      acceptAll: all("accept", {}),
      rejectAll: all("reject", {}),
      acceptShown: (view2) => this.resolveAll(view2, "accept", this.shown(view2)),
      rejectShown: (view2) => this.resolveAll(view2, "reject", this.shown(view2)),
      acceptFormatting: all("accept", { formatting: true }),
      rejectFormatting: all("reject", { formatting: true }),
      previous: goToPreviousChange,
      next: goToNextChange
    })[key3]?.(view);
  }
  policy() {
    return this.host.getRevisionPolicy?.() ?? { accept: "any", reject: "any" };
  }
  /** Accept or Reject: the change at the caret, when the policy lets this author resolve it. */
  resolveOne(view, mode) {
    let range = changeAtCursor(view), author = this.host.getReviewAuthor();
    return !view.editable || !range || !revisionPolicyAllows(this.policy()[mode], range, view.state.doc, author) ? false : ((mode === "accept" ? acceptRevisionRange : rejectRevisionRange)(view, range), true);
  }
  /** Accept or Reject All (shown, formatting): `own` keeps only the current author's changes. */
  resolveAll(view, mode, filter) {
    let allowed = revisionRuleFilter(this.policy()[mode], filter, this.host.getReviewAuthor());
    return allowed ? (mode === "accept" ? acceptAllChanges : rejectAllChanges)(view, allowed) : false;
  }
  /** The changes Show Markup shows, for Accept and Reject All Changes Shown. */
  shown(view) {
    return shownChanges(this.host.getReviewMarkup?.() ?? DEFAULT_REVIEW_MARKUP, reviewersOf(view));
  }
  handleComments(key3) {
    let view = this.host.getView();
    if (key3 === "delete") {
      let id = view && commentIdsAtSelection(view)[0];
      id && this.deleteById(id);
      return;
    }
    if (key3 === "previous" || key3 === "next") {
      view && goToComment(view, key3);
      return;
    }
    key3 === "toggle" ? this.commentsPanel.isOpen ? this.commentsPanel.close() : this.commentsPanel.open() : view?.editable && this.host.canEditComments() && this.commentsPanel.open(true), this.host.refresh();
  }
};

// src/docx/backstage-home.ts
function renderHome({ handlers, t, content }) {
  let title = document.createElement("h2");
  title.textContent = t("Home");
  let name = document.createElement("h3");
  name.className = "dve-backstage-title", name.textContent = handlers.summary().fileName;
  let actions = document.createElement("div");
  actions.className = "dve-backstage-home-actions";
  for (let [label, command] of [
    ["Blank document", "new"],
    ["Open", "open"],
    ["Save a copy as DOCX", "export"]
  ]) {
    let button2 = document.createElement("button");
    button2.type = "button", button2.className = "dve-backstage-primary", button2.textContent = t(label), button2.addEventListener("click", () => {
      handlers.close(), handlers.fileCommand(command);
    }), actions.append(button2);
  }
  let note = document.createElement("p");
  note.className = "dve-backstage-muted", note.textContent = t("Files are processed entirely in the browser."), content.replaceChildren(title, name, actions, note);
}

// src/docx/backstage-account.ts
function renderAccount({ handlers, t, content }) {
  defineConnectedServices();
  let title = document.createElement("h2");
  title.textContent = t("Account");
  let services = document.createElement(
    "office-ui-connected-services"
  );
  services.providers = handlers.fileProviders(), services.labels = connectedServicesLabels(t), content.replaceChildren(title, services);
}

// src/docx/chrome-icons.ts
var paths = {
  save: "M4 3h9l3 3v11H4z M7 3v4h6V3 M7 17v-5h6v5",
  undo: "M8 5 4 9l4 4 M4 9h8a4 4 0 0 1 0 8H9",
  redo: "M12 5l4 4-4 4 M16 9H8a4 4 0 0 0 0 8h3",
  search: "M9 4a5 5 0 1 0 0 10A5 5 0 0 0 9 4z M13 13l4 4",
  comment: "M4 4h12v9H9l-4 3v-3H4z",
  back: "M12 4 6 10l6 6",
  file: "M6 3h6l4 4v10H6z M12 3v4h4",
  folder: "M3 6h5l2 2h7v8H3z",
  copy: "M7 7h9v10H7z M4 4h9v2 M4 4v10h2",
  print: "M6 8V3h8v5 M4 8h12v6h-2 M6 12h8v5H6z",
  info: "M10 3a7 7 0 1 0 0 14 7 7 0 0 0 0-14z M10 9v4 M10 6.5v.5",
  warning: "M10 3 2 17h16z M10 8v4 M10 14.5v.5",
  pageView: "M5 3h10v14H5z M8 7h4 M8 10h4",
  webView: "M3 5h14v10H3z M3 8h14",
  settings: "M10 7a3 3 0 1 0 0 6 3 3 0 0 0 0-6z M10 2v2 M10 16v2 M2 10h2 M16 10h2 M4.3 4.3l1.4 1.4 M14.3 14.3l1.4 1.4 M15.7 4.3l-1.4 1.4 M5.7 14.3l-1.4 1.4",
  minus: "M5 10h10",
  plus: "M5 10h10 M10 5v10"
};
function icon(name) {
  let svg = document.createElementNS("http://www.w3.org/2000/svg", "svg");
  svg.setAttribute("viewBox", "0 0 20 20"), svg.setAttribute("width", "16"), svg.setAttribute("height", "16"), svg.setAttribute("aria-hidden", "true"), svg.classList.add("dve-icon");
  let path = document.createElementNS("http://www.w3.org/2000/svg", "path");
  return path.setAttribute("d", paths[name]), path.setAttribute("fill", "none"), path.setAttribute("stroke", "currentColor"), path.setAttribute("stroke-width", "1.5"), path.setAttribute("stroke-linecap", "round"), path.setAttribute("stroke-linejoin", "round"), svg.append(path), svg;
}

// src/docx/cloud-labels.ts
var LABEL_KEYS = {
  signInHeading: "cloud.signInHeading",
  signInText: "cloud.signInText",
  signIn: "cloud.signIn",
  signOut: "cloud.signOut",
  providers: "cloud.providers",
  recent: "cloud.recent",
  myFiles: "cloud.myFiles",
  location: "cloud.location",
  searchPlaceholder: "cloud.searchPlaceholder",
  openLink: "cloud.openLink",
  openLinkPlaceholder: "cloud.openLinkPlaceholder",
  openLinkButton: "cloud.openLinkButton",
  files: "cloud.files",
  name: "cloud.name",
  modified: "cloud.modified",
  size: "cloud.size",
  loadMore: "cloud.loadMore",
  loading: "cloud.loading",
  empty: "cloud.empty",
  emptySearch: "cloud.emptySearch",
  unsupported: "cloud.unsupported",
  opening: "cloud.opening",
  openingPercent: "cloud.openingPercent",
  cancel: "cloud.cancel",
  folder: "cloud.folder",
  failed: "cloud.failed"
};
function cloudFileLabels(locale) {
  let labels2 = {};
  for (let [field2, key3] of Object.entries(LABEL_KEYS)) labels2[field2] = translate(locale, key3);
  return labels2;
}

// src/docx/backstage-open.ts
function renderOpenPlaces({ handlers, t, content }, providers, device, heading2) {
  defineOpenPlaces();
  let places = document.createElement("office-ui-open-places");
  places.providers = providers, places.accept = ["docx"], places.labels = {
    ...cloudFileLabels(handlers.locale()),
    thisDevice: t("This device"),
    places: t("cloud.providers")
  }, places.locale = handlers.locale(), places.addEventListener("office-cloud-file-open", (event) => {
    let { file } = event.detail;
    handlers.openCloudFile(file);
  }), places.append(...device()), content.replaceChildren(heading2, places);
}

// src/docx/backstage-pages.ts
var heading = (text, level = "h2") => {
  let element = document.createElement(level);
  return element.textContent = text, element;
}, paragraph = (text, className = "") => {
  let element = document.createElement("p");
  return element.textContent = text, className && (element.className = className), element;
}, primary = (label, onClick) => {
  let button2 = document.createElement("button");
  return button2.type = "button", button2.className = "dve-backstage-primary", button2.textContent = label, button2.addEventListener("click", onClick), button2;
}, labelled2 = (label, control) => {
  let wrap = document.createElement("label");
  wrap.className = "dve-backstage-field";
  let text = document.createElement("span");
  return text.textContent = label, control.setAttribute("aria-label", label), wrap.append(text, control), wrap;
};
function card(title, description, action) {
  let el = document.createElement("div");
  el.className = "dve-backstage-card";
  let text = document.createElement("div");
  return text.append(heading(title, "h3"), paragraph(description, "dve-backstage-muted")), el.append(text, action), el;
}
var facts = (rows, t) => {
  let list = document.createElement("dl");
  list.className = "dve-backstage-facts";
  for (let [label, value] of rows) {
    let term = document.createElement("dt");
    term.textContent = t(label);
    let detail2 = document.createElement("dd");
    detail2.textContent = value, list.append(term, detail2);
  }
  return list;
}, PROPERTY_LABELS = [
  ["title", "Title"],
  ["subject", "Subject"],
  ["creator", "Author"],
  ["keywords", "Tags"],
  ["description", "Comments"]
];
function propertyFields(model, handlers, t) {
  let list = document.createElement("div");
  list.className = "dve-backstage-property-fields";
  for (let [key3, label] of PROPERTY_LABELS) {
    let input = document.createElement("input");
    input.type = "text", input.value = model.properties?.[key3] ?? "", input.readOnly = handlers.readOnly?.() ?? false, input.addEventListener("change", () => handlers.setProperty(key3, input.value)), list.append(labelled2(t(label), input));
  }
  return list;
}
function renderInfo({ handlers, t, content }) {
  let { fileName, model, stats, words, saveState } = handlers.summary(), section3 = sectionsOf(model)[0], size = section3 ? pageSizeOf(section3) : null, status = saveState === "dirty" ? "Unsaved changes" : saveState === "saved-local" ? "Saved to this device" : "Saved", title = heading(fileName);
  title.classList.add("dve-backstage-title");
  let notes = document.createElement("ul");
  notes.className = "dve-compatibility-notes";
  for (let warning of model.warnings) {
    let item = document.createElement("li"), text = document.createElement("span");
    text.textContent = warning, item.append(icon("warning"), text), notes.append(item);
  }
  if (!model.warnings.length) {
    let item = document.createElement("li");
    item.className = "dve-compatibility-empty", item.textContent = t("No compatibility notes for this document."), notes.append(item);
  }
  let left = document.createElement("div");
  left.append(
    title,
    paragraph(t(status), "dve-backstage-muted"),
    ...signaturePanel(document, model.signatures, handlers.locale()),
    card(
      t("Inspect document"),
      t("Before publishing this file, check it for hidden properties and personal information."),
      primary(t("Check for Issues"), () => handlers.inspectDocument?.())
    ),
    paragraph(t("Compatibility notes"), "dve-backstage-muted"),
    notes,
    heading(t("Manage document"), "h3"),
    facts(
      [
        ["Track changes", model.trackChanges ? t("On") : t("Off")],
        ["Tracked changes", String(stats.revisions)],
        ["Comments", String(stats.comments)]
      ],
      t
    )
  );
  let right = document.createElement("aside");
  right.className = "dve-backstage-properties", right.append(heading(t("Properties"), "h3"), propertyFields(model, handlers, t)), right.append(
    facts(
      [
        ["Words", String(words)],
        ["Characters", String(stats.characters)],
        ["Characters (with spaces)", String(stats.charactersWithSpaces)],
        ["Paragraphs", String(stats.paragraphs)],
        ["Tables", String(stats.tables)],
        ["Sections", String(stats.sections)],
        ["Page size", size ? size.toUpperCase() : t("Custom")],
        ["Orientation", section3?.orientation === "landscape" ? t("Landscape") : t("Portrait")]
      ],
      t
    )
  );
  let layout = document.createElement("div");
  layout.className = "dve-backstage-columns", layout.append(left, right), content.replaceChildren(heading(t("Info")), layout);
}
function renderNew({ handlers, t, content }) {
  let blank2 = document.createElement("button");
  blank2.type = "button", blank2.className = "dve-backstage-tile";
  let preview = document.createElement("span");
  preview.className = "dve-backstage-tile-preview";
  let label = document.createElement("span");
  label.textContent = t("Blank document"), blank2.append(preview, label), blank2.setAttribute("aria-label", t("Blank document")), blank2.addEventListener("click", () => {
    handlers.close(), handlers.fileCommand("new");
  }), content.replaceChildren(heading(t("New")), blank2);
}
function renderOpen(context) {
  let { handlers, t, content } = context, device = () => [
    paragraph(t("Open a Word document (.docx or .doc) from this device.")),
    primary(t("Browse\u2026"), () => {
      handlers.close(), handlers.fileCommand("open");
    }),
    paragraph(t("Files are processed entirely in the browser."), "dve-backstage-muted")
  ], providers = handlers.fileProviders();
  if (providers.length) return renderOpenPlaces(context, providers, device, heading(t("Open")));
  content.replaceChildren(heading(t("Open")), ...device());
}
function renderSaveAs({ handlers, t, content }) {
  let { fileName, extension = "docx", binaryCopyAvailable } = handlers.summary(), name = document.createElement("input");
  name.type = "text", name.value = withExtension(fileName, extension);
  let format = document.createElement("select"), labels2 = {
    docx: "Word Document (*.docx)",
    docm: "Word Macro-Enabled Document (*.docm)",
    dotx: "Word Template (*.dotx)",
    dotm: "Word Macro-Enabled Template (*.dotm)"
  };
  for (let template of [false, true]) {
    let key3 = wordOutputExtension(template, extension.endsWith("m")), option = document.createElement("option");
    option.value = key3, option.textContent = t(labels2[key3]), format.append(option);
  }
  if (binaryCopyAvailable) {
    let option = document.createElement("option");
    option.value = "doc", option.textContent = t("Word 97-2003 Document (*.doc)"), format.append(option);
  }
  let limits = paragraph(
    t(
      "Downloads a separate .doc copy with supported text, formatting and VBA edits. Keep the original file."
    ),
    "dve-backstage-muted"
  );
  limits.hidden = true, format.value = extension, format.addEventListener("change", () => {
    limits.hidden = format.value !== "doc", name.value.trim() && (name.value = withExtension(name.value.trim(), format.value));
  });
  let save = () => {
    if (!name.value.trim()) return;
    let target = withExtension(name.value.trim(), format.value);
    handlers.close(), handlers.fileCommand("saveAs", target);
  };
  name.addEventListener("keydown", (event) => {
    event.key === "Enter" && save();
  }), content.replaceChildren(
    heading(t("Save As")),
    paragraph(t("Save a copy of this document to your device."), "dve-backstage-muted"),
    labelled2(t("File name"), name),
    labelled2(t("Format"), format),
    limits,
    primary(t("Save"), save)
  );
}
function renderPrint({ handlers, t, content }) {
  let { model } = handlers.summary(), section3 = sectionsOf(model)[0], inches = (twips2) => `${(twips2 / 1440).toFixed(2).replace(/\.?0+$/, "")}"`;
  content.replaceChildren(
    heading(t("Print")),
    primary(t("Print"), () => {
      handlers.close(), handlers.fileCommand("print");
    }),
    facts(
      [
        [
          "Paper size",
          section3 ? `${pageSizeOf(section3)?.toUpperCase() ?? t("Custom")} (${inches(section3.pageWidthTwips)} \xD7 ${inches(section3.pageHeightTwips)})` : ""
        ],
        ["Orientation", section3?.orientation === "landscape" ? t("Landscape") : t("Portrait")]
      ],
      t
    ),
    paragraph(
      t(
        "Printing uses the browser print dialog. Page breaks come from Print Layout, which approximates Word."
      ),
      "dve-backstage-muted"
    )
  );
}
function renderExport({ handlers, t, content }) {
  let { extension = "docx" } = handlers.summary(), copy = t("Save a copy as DOCX").replace(/docx/i, extension.toUpperCase()), run = (command) => () => {
    handlers.close(), handlers.fileCommand(command);
  };
  content.replaceChildren(
    heading(t("Export")),
    card(
      t("Create a PDF"),
      t("Save the document as a PDF with selectable text, with the pages of Print Layout."),
      primary(t("Create PDF"), run("exportPdf"))
    ),
    card(
      copy,
      t("Download the document as a Word .docx file.").replace(/\.docx/i, `.${extension}`),
      primary(copy, run("export"))
    ),
    card(
      t("Export as plain text"),
      t("Download the text only, without formatting, pictures or notes."),
      primary(t("Export as plain text"), run("exportText"))
    )
  );
}

// src/docx/backstage-trust.ts
var FONT_DOWNLOADS_OPTION = "allowFontDownloads", FONT_DOWNLOADS_INFO = "When on, your browser contacts fonts.googleapis.com and fonts.gstatic.com (or the font server your organisation set up) to get missing fonts. When off, text uses installed, embedded or substitute fonts, so line breaks can differ from Word.";
function trustCategory(context, options, macrosDisabled) {
  let { t } = context;
  return {
    id: "trust",
    label: t("Trust Center"),
    description: t("Help keep your documents safe and secure."),
    sections: [
      ...options.allowFontDownloads === void 0 ? [] : [
        {
          id: "trustSettings",
          title: t("Security settings"),
          description: t(
            "These settings help keep the content you open safe. We recommend the defaults."
          ),
          controls: [
            {
              kind: "toggle",
              key: FONT_DOWNLOADS_OPTION,
              label: t("Download fonts that are not installed or embedded (Google Fonts)"),
              info: t(FONT_DOWNLOADS_INFO),
              ...options.fontDownloadsLocked ? { disabled: t("This setting is managed by your organization") } : {}
            }
          ]
        }
      ],
      macroSettingsSection(options.locale, macrosDisabled)
    ]
  };
}

// src/docx/backstage-options.ts
var LANGUAGES = [
  ["en", "English"],
  ["fr", "Fran\xE7ais"],
  ["de", "Deutsch"],
  ["es", "Espa\xF1ol"],
  ["zh-CN", "\u7B80\u4F53\u4E2D\u6587"]
], BOOLEAN_KEYS = [
  ...Object.keys(WORD_PROOFING_DEFAULTS).filter(isWordProofingKey),
  "showRuler",
  "showMarks",
  "showBookmarks",
  "showThumbnails",
  "updateFieldsBeforePrint",
  "allowFontDownloads"
], KEYS = ["locale", "theme", "author", ...BOOLEAN_KEYS];
function wordCategories(context, current2, quickAccess, handlers) {
  let { t } = context, toggle = (key3, label) => current2[key3] === void 0 ? [] : [{ kind: "toggle", key: key3, label: t(label) }], display = [
    {
      id: "page",
      title: t("Page display options"),
      controls: [...toggle("showRuler", "Ruler"), ...toggle("showThumbnails", "Page thumbnails")]
    },
    {
      id: "marks",
      title: t("Formatting marks"),
      controls: toggle("showMarks", "Show paragraph marks")
    },
    {
      id: "printing",
      title: t("Printing options"),
      controls: toggle("updateFieldsBeforePrint", "Update fields before printing")
    }
  ].filter((section3) => section3.controls.length), content = toggle("showBookmarks", "Show bookmarks");
  return [
    {
      id: "general",
      label: t("General"),
      description: optionText(context, "General options for working with {product}."),
      sections: [
        userInterfaceSection(context),
        personalizeSection(
          context,
          [
            { kind: "text", key: "author", label: t("User name"), maxLength: 64 },
            {
              kind: "select",
              key: "theme",
              label: t("Office Theme"),
              choices: [
                { value: "auto", label: t("Automatic") },
                { value: "light", label: t("Light") },
                { value: "dark", label: t("Dark") }
              ]
            }
          ],
          t("Options apply to this editor and are not stored between sessions.")
        )
      ]
    },
    {
      id: "display",
      label: t("Display"),
      description: t("Change how document content is displayed on the screen."),
      sections: display,
      ...display.length ? {} : { disabled: t("Not available yet. The editing behaviour is fixed.") }
    },
    proofingCategory(context, WORD_PROOFING_DEFAULTS, {
      key: "spellCheck",
      info: "Uses your browser's spell checker while you edit."
    }),
    recoveryCategory(t),
    {
      id: "data",
      label: t("Data"),
      description: t("Choose how Word reads CSV recipient lists for mail merge."),
      sections: [
        {
          id: "mail-merge",
          title: t("Mail Merge"),
          controls: [
            {
              kind: "select",
              key: "recipientCsvDelimiter",
              label: t("CSV field separator"),
              choices: RECIPIENT_DELIMITERS.map(({ value, label }) => ({
                value,
                label: t(label)
              }))
            }
          ]
        }
      ]
    },
    {
      id: "language",
      label: t("Language"),
      description: t("Set the Office Language Preferences."),
      sections: [
        {
          id: "display-language",
          title: t("Office display language"),
          description: t("Choose the language for menus, buttons and messages."),
          controls: [
            {
              kind: "select",
              key: "locale",
              label: t("Display language"),
              choices: LANGUAGES.map(([value, label]) => ({ value, label }))
            }
          ]
        }
      ]
    },
    unavailableCategory(context, "accessibility"),
    content.length ? {
      id: "advanced",
      label: t("Advanced"),
      description: optionText(context, "Advanced options for working with {product}."),
      sections: [{ id: "content", title: t("Show document content"), controls: content }]
    } : unavailableCategory(context, "advanced"),
    {
      id: "ribbon",
      label: t("Customize Ribbon"),
      description: t("Customize the Ribbon and keyboard shortcuts."),
      sections: [],
      custom: true
    },
    quickAccessCategory(t, quickAccess),
    addInOptionsCategory(current2.locale, t, handlers.manageAddIns),
    trustCategory(context, current2, handlers.macrosDisabled?.() ?? false)
  ];
}
function dialogValues(current2) {
  let values = {
    locale: current2.locale,
    theme: current2.theme === "light" || current2.theme === "dark" ? current2.theme : "auto",
    author: current2.author,
    recipientCsvDelimiter: readRecipientDelimiter()
  };
  for (let key3 of BOOLEAN_KEYS) {
    let value = current2[key3] ?? (isWordProofingKey(key3) ? WORD_PROOFING_DEFAULTS[key3] : void 0);
    value !== void 0 && (values[key3] = value);
  }
  return values;
}
function createWordOptions(handlers, t) {
  defineOptionsDialog();
  let element = document.createElement("office-ui-options-dialog");
  element.className = "dve-options";
  let ribbon = document.createElement("div");
  ribbon.slot = "pane-ribbon", ribbon.className = "dve-options-ribbon", element.append(ribbon);
  let context = { product: "Word", t }, quickAccess = handlers.quickAccess ?? createQuickAccessPreferences(
    element.ownerDocument,
    "docx",
    (command) => command.kind === "file" && handlers.customization().fileCommands.has(command.id)
  ), hiddenOnOpen = [], layoutOnOpen = EMPTY_RIBBON_LAYOUT, build2 = () => {
    let current2 = handlers.options();
    element.setAttribute("heading", t("Options")), element.labels = optionsLabels(context), element.categories = wordCategories(context, current2, quickAccess, handlers), element.values = {
      ...dialogValues(current2),
      ...handlers.recovery?.options,
      ...quickAccess.values
    }, element.defaults = {
      ...DEFAULT_RECOVERY_OPTIONS,
      ...QUICK_ACCESS_DEFAULTS,
      theme: "auto",
      recipientCsvDelimiter: DEFAULT_RECIPIENT_DELIMITER,
      ...WORD_PROOFING_DEFAULTS,
      ...Object.fromEntries(
        BOOLEAN_KEYS.filter(
          (key3) => !isWordProofingKey(key3) && current2[key3] !== void 0 && !(key3 === "allowFontDownloads" && current2.fontDownloadsLocked)
        ).map((key3) => [key3, false])
      )
    };
  };
  element.addEventListener("office-options-change", (event) => {
    let { values, changed } = event.detail;
    handlers.recovery?.apply(values, changed);
    for (let key3 of KEYS) changed.includes(key3) && handlers.setOption(key3, String(values[key3]));
    changed.includes("recipientCsvDelimiter") && writeRecipientDelimiter(values.recipientCsvDelimiter), quickAccess.apply(values, changed) && handlers.refreshQuickAccess?.(), build2();
  }), element.addEventListener("office-options-cancel", () => {
    let ribbon2 = handlers.ribbon();
    JSON.stringify(layoutOnOpen) !== JSON.stringify(readRibbonLayout()) && (ribbon2 ? arrangeRibbon(ribbon2, layoutOnOpen) : writeRibbonLayout(layoutOnOpen)), hiddenOnOpen.join() !== handlers.hiddenActions().join() && handlers.setHiddenActions([...hiddenOnOpen]);
  });
  for (let name of ["office-options-change", "office-options-cancel"])
    element.addEventListener(name, () => setTimeout(() => handlers.close(), 0));
  return {
    element,
    show(category = "general") {
      build2(), hiddenOnOpen = [...handlers.hiddenActions()], layoutOnOpen = readRibbonLayout(), ribbon.replaceChildren(), import('./backstage-customize-SAJKEZP4.js').then(
        ({ renderCustomizeRibbon }) => renderCustomizeRibbon(ribbon, handlers, t)
      ), element.category = category, element.show();
    },
    relocalize: build2
  };
}

// src/docx/backstage.ts
var NAV = [
  { id: "home", label: "Home" },
  { id: "info", label: "Info" },
  { id: "new", label: "New" },
  { id: "open", label: "Open" },
  { id: "save", label: "Save" },
  { id: "saveAs", label: "Save As" },
  { id: "print", label: "Print" },
  { id: "export", label: "Export" },
  { id: "account", label: "Account" },
  { id: "options", label: "Options", footer: true }
], RENDERERS = {
  home: renderHome,
  info: renderInfo,
  new: renderNew,
  open: renderOpen,
  saveAs: renderSaveAs,
  print: renderPrint,
  export: renderExport,
  account: renderAccount
};
function createBackstage(handlers) {
  defineBackstage();
  let element = document.createElement("office-ui-backstage");
  element.className = "dve-backstage";
  let focus = backstageFocus(element), t = (text) => translateUiText(element, text), pages = /* @__PURE__ */ new Map();
  for (let { id } of NAV) {
    if (id === "save" || id === "options") continue;
    let page = document.createElement("div");
    page.className = "dve-backstage-content", page.dataset.backstagePage = id, page.hidden = true, pages.set(id, page), element.append(page);
  }
  let hostPages = createHostBackstagePages(element, {
    context: (region) => handlers.regionContext(region),
    pageClass: "dve-backstage-content",
    label: "[docx-editor]"
  }), hidden = (id) => id === "account" && !handlers.fileProviders().length || handlers.customization().backstagePages.has(id), current2 = "info", options = createWordOptions(handlers, t), draw = (page) => {
    current2 = page, RENDERERS[page]({ handlers, t, content: pages.get(page) });
  }, showOptions = (category) => {
    element.open && (element.open = false, focus.close()), handlers.close(), options.show(category);
  }, localize = () => {
    let locale = normalizeEditorLocale(element.dataset.editorLocale);
    element.setAttribute("label", translate(locale, "File")), element.setAttribute("back-label", translate(locale, "Back to document")), hostPages.setPages(handlers.customization().extraPages), element.items = hostPages.items(
      NAV.filter(({ id }) => !hidden(id)).map(({ id, label, footer }) => ({
        id,
        label: t(label),
        ...footer ? { group: "footer" } : {}
      }))
    );
  };
  return localize(), element.addEventListener("office-backstage-select", (event) => {
    let { id } = event.detail;
    hostPages.show(id) || (id === "save" ? (event.preventDefault(), handlers.close(), handlers.fileCommand("save")) : id === "options" ? (event.preventDefault(), showOptions()) : draw(id));
  }), element.addEventListener("office-backstage-close", (event) => {
    event.detail.reason !== "api" && (event.preventDefault(), handlers.close());
  }), {
    element,
    optionsDialog: options.element,
    open(requested = "home") {
      if (handlers.customization().fileHidden) return;
      let page = hidden(requested === "customize" ? "options" : requested) ? "home" : requested;
      if (page === "options" || page === "customize") {
        showOptions(page === "customize" ? "ribbon" : void 0);
        return;
      }
      focus.open(), draw(page), element.show(page);
    },
    close() {
      element.open && (element.open = false), focus.close();
    },
    get isOpen() {
      return element.open;
    },
    relocalize() {
      localize(), options.relocalize(), element.open && draw(current2);
    },
    refresh() {
      localize(), hostPages.refresh();
    },
    destroy() {
      hostPages.destroy();
    }
  };
}

// src/docx/ribbon-actions.ts
function createRibbonActions(handlers) {
  defineRibbonActions();
  let element = document.createElement("office-ui-ribbon-actions");
  element.className = "dve-ribbon-actions", element.slot = "actions", element.mode = "editing", element.addEventListener(
    "office-ribbon-mode",
    (event) => handlers.setReadOnly(event.detail.mode === "viewing")
  ), element.addEventListener("office-ribbon-comments", () => handlers.toggleComments()), element.addEventListener("office-ribbon-share", () => handlers.share());
  let relocalize = (locale) => {
    element.modeLabel = translate(locale, "Editing mode"), element.modes = [
      { value: "editing", label: translate(locale, "Editing") },
      { value: "viewing", label: translate(locale, "Viewing") }
    ], element.commentsLabel = translate(locale, "Comments"), element.commentsTitle = translate(locale, "Show comments"), element.shareLabel = translate(locale, "Share"), element.shareTitle = translate(locale, "Share");
  };
  return relocalize("en"), {
    element,
    setReadOnly(readOnly) {
      element.mode = readOnly ? "viewing" : "editing";
    },
    setCommentsOpen(open2) {
      element.commentsPressed = open2;
    },
    setSharing(active2) {
      element.sharePressed = active2;
    },
    relocalize
  };
}

// src/docx/title-bar.ts
var SAVE_STATE_TEXT = {
  saved: "Saved",
  dirty: "Unsaved changes",
  saving: "Saving\u2026",
  "saved-local": "Saved to this PC"
};
function ribbonCommands(ribbon) {
  let seen = /* @__PURE__ */ new Set(), commands = [];
  for (let control of ribbon.querySelectorAll(
    ".ribbon-panel button[aria-label]:not([data-dve-hidden]), .ribbon-panel select[aria-label]:not([data-dve-hidden])"
  )) {
    let label = control.getAttribute("aria-label");
    seen.has(label) || inHostHiddenTab(control) || (seen.add(label), commands.push({ label, control }));
  }
  return commands;
}
function runCommand(ribbon, control) {
  let panel = control.closest(".ribbon-panel");
  (panel && tabButtons(ribbon).find((button2) => button2.dataset.tab === panel.dataset.ribbonTab))?.click(), control instanceof HTMLSelectElement ? control.focus() : control.click();
}
var TELL_ME_LIMIT = 8;
function createTitleBar(handlers, preferences) {
  defineSearchField(), defineSwitch(), defineTitleBar();
  let element = document.createElement("office-ui-title-bar");
  element.className = "dve-titlebar", element.setAttribute("mobile-quick-access", ""), element.setAttribute("part", "title-bar");
  let toolbar = createQuickAccessToolbar({
    titleBar: element,
    preferences,
    run(command) {
      command.kind === "history" ? handlers.history(command.id) : handlers.fileCommand(command.id);
    }
  }), model = {
    fileName: "",
    saveState: "saved",
    saveDetail: void 0,
    readOnly: false
  }, found = /* @__PURE__ */ new Map(), render = () => {
    let t = (text) => translateUiText(element, text), prompt = t("Tell me what you want to do");
    element.state = {
      appMark: "W",
      fileName: model.fileName,
      status: model.saveDetail ?? t(SAVE_STATE_TEXT[model.saveState]),
      tone: model.saveState === "saving" ? "saving" : "idle",
      quickAccess: toolbar.render(t, (command) => ({
        disabled: command.kind === "history" && model.readOnly
      })),
      search: {
        placeholder: prompt,
        label: prompt,
        heading: prompt,
        empty: t("No matching commands"),
        match(query) {
          let ribbon = handlers.ribbon(), needle = query.trim().toLocaleLowerCase();
          if (found = /* @__PURE__ */ new Map(), !ribbon || !needle) return [];
          let matches = [];
          for (let { label, control } of ribbonCommands(ribbon))
            if (!control.disabled && label.toLocaleLowerCase().includes(needle) && (found.set(label, control), matches.push({ id: label, label }), matches.length === TELL_ME_LIMIT))
              break;
          return matches;
        }
      }
    };
  };
  return element.addEventListener("office-command-search", (event) => {
    let { command } = event.detail, control = command ? found.get(command) : void 0, ribbon = handlers.ribbon();
    control && ribbon && runCommand(ribbon, control);
  }), render(), {
    element,
    quickAccessRow: toolbar.row,
    setFileName(value) {
      model.fileName = value, render();
    },
    setSaveState(value, detail2) {
      model.saveState = value, model.saveDetail = value === "saving" ? detail2 : void 0, render();
    },
    setReadOnly(readOnly) {
      model.readOnly = readOnly, render();
    },
    relocalize: render
  };
}

// src/docx/editor-chrome.ts
var DEFAULT_FILE_NAME2 = "Document1.docx", EditorChrome = class {
  constructor(host) {
    this.host = host;
    let quickAccess = createQuickAccessPreferences(
      host.element.ownerDocument,
      "docx",
      (command) => command.kind === "file" && host.customization().fileCommands.has(command.id)
    );
    this.titleBar = createTitleBar(
      {
        fileCommand: (command) => {
          this.run(command);
        },
        history: (key3) => host.history(key3),
        ribbon: () => host.ribbon()
      },
      quickAccess
    ), this.ribbonActions = createRibbonActions({
      setReadOnly: (readOnly) => host.setReadOnly(readOnly),
      toggleComments: () => host.toggleComments(),
      share: () => {
        this.run("share");
      }
    }), this.backstage = createBackstage({
      fileCommand: (command, fileName) => {
        this.run(command, fileName);
      },
      close: () => this.closeBackstage(),
      summary: () => ({
        fileName: this._fileName,
        extension: host.wordExtension?.() ?? "docx",
        binaryCopyAvailable: host.binaryCopyAvailable?.() === true,
        model: host.model(),
        words: host.wordCount(),
        stats: documentStats(host.model()),
        saveState: this.state
      }),
      ...host.recovery ? { recovery: host.recovery } : {},
      options: () => host.options(),
      manageAddIns: () => host.manageAddIns(),
      macrosDisabled: () => host.element.hasAttribute("disable-macros"),
      setOption: (key3, value) => host.setOption(key3, value),
      quickAccess,
      refreshQuickAccess: () => this.titleBar.relocalize(),
      readOnly: () => host.readOnly(),
      setProperty: (key3, value) => {
        if (host.readOnly()) return;
        let model = host.model();
        if ((model.properties?.[key3] ?? "") === value) return;
        let next = { ...model.properties };
        value ? next[key3] = value : delete next[key3], Object.keys(next).length ? model.properties = next : delete model.properties, this.setSaveState("dirty");
      },
      ribbon: () => host.ribbon(),
      hiddenActions: () => host.hiddenActions(),
      setHiddenActions: (ids) => host.setHiddenActions(ids),
      customization: () => host.customization(),
      regionContext: (region) => host.regionContext(region),
      fileProviders: () => host.fileProviders?.() ?? [],
      openCloudFile: (file) => this.openCloudFile(file),
      locale: () => host.locale(),
      inspectDocument: () => {
        this.closeBackstage(), host.inspectDocument?.();
      }
    }), this.statusBar = createStatusBar({
      setViewMode: (mode) => host.setViewMode(mode),
      setZoom: (percent2) => host.setZoom(percent2),
      showCompatibilityNotes: () => this.backstage.open("info"),
      showWordCount: (anchor) => host.showWordCount(anchor)
    }), this.signatures = createSignatureChrome(document, () => this.backstage.open("info")), this.statusBar.element.append(this.signatures.badge), this.fileInput = document.createElement("input"), this.fileInput.type = "file", this.fileInput.accept = ".docx,.docm,.dotx,.dotm,.doc,.rtf,.odt,.ott,.fodt,.pdf", this.fileInput.hidden = true, this.fileInput.className = "dve-file-input", this.fileInput.addEventListener("change", () => {
      this.openSelectedFile();
    }), this.titleBar.setFileName(this._fileName), this.titleBar.setSaveState(this.state), this.statusBar.setViewMode("draft"), this.statusBar.setZoom(100);
  }
  host;
  titleBar;
  ribbonActions;
  backstage;
  statusBar;
  /** The signature badge (status bar) and load notice (under the ribbon). */
  signatures;
  fileInput;
  /** File > Export > Create a PDF's Options step, loaded and added on first use. */
  pdfOptions;
  ribbon;
  shareDialog;
  _fileName = DEFAULT_FILE_NAME2;
  sourceName = DEFAULT_FILE_NAME2;
  state = "saved";
  /** Adds the chrome around an existing frame: title bar first, status bar and backstage last. */
  mount(frame, ribbon) {
    frame.prepend(this.titleBar.element), frame.append(
      this.statusBar.element,
      this.backstage.element,
      this.backstage.optionsDialog,
      this.fileInput
    ), this.ribbon = ribbon, ribbon.append(this.ribbonActions.element), ribbon.after(this.titleBar.quickAccessRow, this.signatures.notice), ribbon.addEventListener("office-ribbon-file", () => this.backstage.open("home")), this.shareDialog = attachShareDialog({
      container: frame,
      host: this.host.share(),
      roomPrefix: "doc",
      defaults: () => ({ userName: this.host.userName() }),
      locale: () => this.host.locale()
    }), this.host.element.addEventListener("collaboration-change", () => {
      this.shareDialog?.refresh(), this.ribbonActions.setSharing(this.host.collaborating());
    });
  }
  get fileName() {
    return this._fileName;
  }
  set fileName(value) {
    this.sourceName = value || DEFAULT_FILE_NAME2, this._fileName = docxFileName(value) || DEFAULT_FILE_NAME2, this.titleBar.setFileName(this._fileName);
  }
  get isDirty() {
    return this.state === "dirty";
  }
  setSaveState(state) {
    this.state = state, this.host.saveStateChanged?.(state), this.titleBar.setSaveState(state);
  }
  setLocale(locale) {
    for (let element of [this.titleBar.element, this.backstage.element, this.statusBar.element])
      element.dataset.editorLocale = locale, localizeElement(element, locale);
    this.statusBar.relocalize(), this.signatures.update(this.host.model().signatures, locale), this.backstage.relocalize(), this.titleBar.relocalize(), this.ribbonActions.relocalize(locale), this.shareDialog?.relocalize(), this.pdfOptions?.then((dialog) => dialog.setLocale(locale));
    let fileTab = this.host.ribbon()?.querySelector(".dve-file-tab");
    fileTab && (fileTab.textContent = translate(locale, "File")), this.fileInput.setAttribute("aria-label", translate(locale, "Open")), this.titleBar.setSaveState(this.state);
  }
  refresh(pageText, wordText) {
    let model = this.host.model();
    this.statusBar.setPageAndWords(pageText, wordText), this.statusBar.setNoteCount(model.warnings.length), this.signatures.update(model.signatures, this.host.locale()), this.statusBar.setLanguage(this.host.element.lang || ""), this.titleBar.setReadOnly(this.host.readOnly()), this.ribbonActions.setReadOnly(this.host.readOnly()), this.ribbonActions.setSharing(this.host.collaborating());
  }
  /** Re-applies the host customisation to the File tab, title bar and ribbon actions. */
  applyCustomization() {
    let resolved = this.host.customization();
    resolved.fileHidden && this.backstage.isOpen && this.closeBackstage(), this.backstage.refresh(), this.statusBar.setNotesAvailable(!resolved.fileHidden), this.signatures.setActivatable(!resolved.fileHidden), this.titleBar.relocalize(), this.ribbonActions.element.noShare = resolved.fileCommands.has("share");
  }
  closeBackstage() {
    this.backstage.close(), this.ribbon?.focusFile?.();
  }
  /** Runs a file command unless a host cancels the `file-command` event to handle it itself. */
  async run(command, fileName) {
    if (this.host.customization().fileCommands.has(command) || (command === "save" || command === "saveAs") && this.saving) return;
    let binary = command === "saveAs" && /\.doc$/i.test(fileName?.trim() ?? "");
    if (command === "saveAs" && fileName?.trim() && !binary) {
      let current2 = this.host.wordExtension?.() ?? "docx", chosen = /\.(do[ct][xm])$/i.exec(fileName.trim())?.[1]?.toLowerCase() ?? current2;
      fileName = withExtension(
        fileName.trim(),
        wordOutputExtension(chosen.startsWith("dot"), current2.endsWith("m"))
      );
    }
    if (announceFileCommand(this.host.element, command, fileName))
      try {
        if (command === "new") await this.newDocument();
        else if (command === "open") await this.open();
        else if (command === "print") this.host.print();
        else if (command === "exportPdf") await this.exportPdf();
        else if (command === "share") this.shareDialog?.open();
        else if (command === "exportText")
          downloadText(plainText(this.host.model()), withExtension(this._fileName, "txt"));
        else if (command === "saveAs") {
          let target = fileName?.trim();
          if (!target) return;
          if (binary) {
            if (!this.host.binaryCopyAvailable?.())
              throw new Error("The original Word 97-2003 format cannot carry these changes.");
            let generation = this.host.fileGeneration?.(), source = this.sourceName;
            this.saving = !0;
            try {
              let bytes = await this.host.save("doc");
              generation === this.host.fileGeneration?.() && this.host.binaryCopyAvailable() && downloadBytes(bytes, wordCopyName(target, source));
            } finally {
              this.saving = !1;
            }
            return;
          }
          this.host.customization().fileCommands.has("save") ? await this.saveDocument("saveAs", !1, target) : announceFileCommand(this.host.element, "save", target) && await this.saveDocument("saveAs", !0, target);
        } else if (command === "save") await this.saveDocument("save");
        else if (command === "export") {
          let generation = this.host.fileGeneration?.(), source = this.sourceName, copyOnly = this.host.saveCopyOnly?.(), bytes = await this.host.save(), name = await savedWordFileName(source, bytes);
          generation === this.host.fileGeneration?.() && downloadBytes(bytes, copyOnly ? wordCopyName(name, source) : name);
        }
      } catch (cause) {
        this.host.reportError(cause instanceof Error ? cause : new Error(String(cause)));
      }
  }
  /** Asks for the PDF options, then downloads the PDF; Cancel exports nothing. */
  async exportPdf() {
    let context = this.host.pdfContext?.() ?? { hasSelection: false }, options = await (await this.pdfOptionsDialog()).choose(context);
    options && downloadBytes((await this.host.exportPdf(options)).bytes, withExtension(this._fileName, "pdf"));
  }
  pdfOptionsDialog() {
    return this.pdfOptions ??= import('./pdf-options-dialog-C2BELO2U.js').then(({ createPdfOptionsDialog }) => {
      let dialog = createPdfOptionsDialog();
      return dialog.setLocale(this.host.locale()), this.fileInput.before(dialog.element), dialog;
    }), this.pdfOptions;
  }
  /** True while a save is pending. */
  saving = false;
  /**
   * Saves to the host's storage when there is one, else downloads a copy. An edit made while the
   * save runs keeps the document dirty: the saved bytes do not contain it.
   */
  async saveDocument(reason, useStorage = true, target = this._fileName) {
    let element = this.host.element, generation = this.host.fileGeneration?.(), current2 = () => this.host.fileGeneration?.() === generation, storage = useStorage ? this.host.storage?.() : void 0, source = this.sourceName, template = /\.dot[xm]$/i.test(target), converting = reason === "saveAs" && template !== (this.host.wordExtension?.() ?? "docx").startsWith("dot"), copyOnly = converting || this.host.saveCopyOnly?.() === true, previous = this.state, acknowledge = this.host.recovery?.saveAcknowledgement(), edited = false, changed = () => edited = true;
    this.saving = true, this.setSaveState("saving"), element.addEventListener("document-change", changed);
    try {
      let bytes = await (converting ? this.host.save(template ? "template" : "document") : this.host.save()), name = await savedWordFileName(target, bytes);
      if (!current2()) return;
      if (copyOnly && (name = wordCopyName(name, source)), storage) {
        let result = await saveToStorageResult(storage, bytes, {
          ...documentSaveMeta(name, copyOnly ? "saveAs" : documentSaveReason(source, name, reason)),
          ...copyOnly ? { keepOriginal: !0 } : {},
          onProgress: (progress) => {
            current2() && this.titleBar.setSaveState(
              "saving",
              saveProgressLabel(progress, (text) => translateUiText(this.titleBar.element, text))
            );
          }
        });
        if (copyOnly || result.keepOriginal) {
          current2() && this.setSaveState(edited ? "dirty" : previous);
          return;
        }
        name = result.fileName;
      } else if (downloadBytes(bytes, name), copyOnly) {
        current2() && this.setSaveState(edited ? "dirty" : previous);
        return;
      }
      if (!current2()) return;
      this.fileName = name, this.setSaveState(edited ? "dirty" : storage ? "saved" : "saved-local"), edited || acknowledge?.(this.fileName);
    } catch (error) {
      throw current2() && this.setSaveState(edited || !copyOnly ? "dirty" : previous), error;
    } finally {
      element.removeEventListener("document-change", changed), this.saving = false;
    }
  }
  /** Opens from the host's storage when it can open, else shows the file picker. */
  async open() {
    let storage = this.host.storage?.();
    if (!storage?.open) return this.fileInput.click();
    let file = await storage.open();
    file && (await this.host.load(file.bytes, file.fileName), this.setSaveState("saved"));
  }
  /**
   * Loads a file chosen in a cloud place. It does not announce `file-command`: the host chose to
   * offer the place. A failed load keeps the File view open and reports the error.
   */
  async openCloudFile(file) {
    if (!this.host.customization().fileCommands.has("open"))
      try {
        await this.host.load(file.bytes, file.fileName, file), this.setSaveState("saved"), this.closeBackstage();
      } catch (cause) {
        this.host.reportError(cause instanceof Error ? cause : new Error(String(cause)));
      }
  }
  async newDocument() {
    let locale = this.host.locale();
    this.isDirty && !await confirmDialog({
      title: translate(locale, "Unsaved changes"),
      message: translate(locale, "Discard unsaved changes and start a new document?"),
      confirmLabel: translate(locale, "Discard"),
      cancelLabel: translate(locale, "Cancel"),
      tone: "danger",
      host: this.host.element
    }) || (this.host.newDocument(), this.fileName = DEFAULT_FILE_NAME2, this.setSaveState("saved"));
  }
  async openSelectedFile() {
    let file = this.fileInput.files?.[0];
    if (file)
      try {
        await this.host.load(new Uint8Array(await file.arrayBuffer()), file.name), this.setSaveState("saved");
      } catch (cause) {
        this.host.reportError(cause instanceof Error ? cause : new Error(String(cause)));
      } finally {
        this.fileInput.value = "";
      }
  }
};
function insertCoverPage(view, text, titleStyle) {
  if (!view.editable) return false;
  let { doc } = view.state, line = (value, attrs = {}) => schema.nodes.paragraph.create(
    { align: "center", spacingAfterTwips: 240, ...attrs },
    value ? schema.text(value) : void 0
  ), cover = [
    line("", { spacingBeforeTwips: 2880 }),
    line(text.title, { ...titleStyle ? { style: titleStyle } : {}, spacingAfterTwips: 480 }),
    line(text.subtitle),
    line(text.author, { spacingBeforeTwips: 1440 }),
    line(text.date)
  ], tr = markGenerated(view.state.tr, cover).insert(0, cover);
  if (doc.firstChild?.type.name === "paragraph") {
    let pos = cover.reduce((size, node) => size + node.nodeSize, 0);
    tr = tr.setNodeAttribute(pos, "pageBreakBefore", true), markGenerated(tr, tr.doc.nodeAt(pos));
  }
  return view.dispatch(closeHistory(tr).scrollIntoView()), true;
}

// src/docx/table-picker.ts
var PICKER_COLUMNS = 10, PICKER_ROWS = 8;
function clampTableSize(value, max) {
  return Number.isFinite(value) ? Math.min(max, Math.max(1, Math.floor(value))) : 1;
}
function openTablePicker(anchor, onPick, onClose) {
  let locale = localeOf(anchor), pop = document.createElement("div");
  pop.className = "ribbon-popover table-picker", pop.setAttribute("role", "dialog"), pop.setAttribute("aria-label", translate(locale, "Insert table"));
  let caption = document.createElement("div");
  caption.className = "table-picker-caption";
  let grid = document.createElement("div");
  grid.className = "table-picker-grid", grid.setAttribute("role", "grid"), grid.tabIndex = 0, grid.setAttribute("aria-label", translate(locale, "Table size"));
  let cells = [], rows = 2, columns = 2, paint = () => {
    caption.textContent = translateTemplate(locale, "table.size", { columns, rows }), cells.forEach((cell, index) => {
      let row3 = Math.floor(index / PICKER_COLUMNS), column = index % PICKER_COLUMNS;
      cell.classList.toggle("active", row3 < rows && column < columns);
    });
  };
  for (let row3 = 0; row3 < PICKER_ROWS; row3++)
    for (let column = 0; column < PICKER_COLUMNS; column++) {
      let cell = document.createElement("div");
      cell.setAttribute("role", "gridcell"), cell.dataset.rows = String(row3 + 1), cell.dataset.columns = String(column + 1), cell.addEventListener("mouseenter", () => {
        rows = row3 + 1, columns = column + 1, paint();
      }), cell.addEventListener("mousedown", (event) => event.preventDefault()), cell.addEventListener("click", () => {
        onPick(row3 + 1, column + 1), onClose();
      }), cells.push(cell), grid.append(cell);
    }
  grid.addEventListener("keydown", (event) => {
    let move = {
      ArrowRight: [0, 1],
      ArrowLeft: [0, -1],
      ArrowDown: [1, 0],
      ArrowUp: [-1, 0]
    }[event.key];
    move ? (event.preventDefault(), rows = Math.min(PICKER_ROWS, Math.max(1, rows + move[0])), columns = Math.min(PICKER_COLUMNS, Math.max(1, columns + move[1])), paint()) : event.key === "Enter" && (event.preventDefault(), onPick(rows, columns), onClose());
  });
  let field2 = (label, value, max) => {
    let wrap = document.createElement("label"), text = document.createElement("span");
    text.textContent = translate(locale, label);
    let input = document.createElement("input");
    return input.type = "number", input.min = "1", input.max = String(max), input.value = String(value), input.setAttribute("aria-label", translate(locale, label)), wrap.append(text, input), { wrap, input };
  }, columnField = field2("Columns", 5, MAX_TABLE_COLUMNS), rowField = field2("Rows", 2, MAX_TABLE_ROWS), insert = document.createElement("button");
  insert.type = "button", insert.className = "table-picker-insert", insert.textContent = translate(locale, "Insert table"), insert.addEventListener("click", () => {
    onPick(
      clampTableSize(Number(rowField.input.value), MAX_TABLE_ROWS),
      clampTableSize(Number(columnField.input.value), MAX_TABLE_COLUMNS)
    ), onClose();
  });
  let custom = document.createElement("div");
  custom.className = "table-picker-custom", custom.append(columnField.wrap, rowField.wrap, insert), pop.append(caption, grid, custom), paint(), mountPopover(anchor, pop, anchor) && grid.focus();
}
var clip = (text) => {
  let value = text.replace(/\s+/g, " ").trim();
  return value.length > 60 ? `${value.slice(0, 57)}\u2026` : value;
};
function goToTargets(doc, model, kind) {
  let targets = [];
  if (kind === "bookmark")
    return bookmarkRanges(doc).filter((range) => !range.name.startsWith("_")).map((range) => ({ label: range.name, pos: range.from, to: range.to }));
  let tables = 0, pictures = 0;
  return doc.descendants((node, pos) => {
    if (kind === "heading" && node.type.name === "paragraph") {
      let level = headingLevel(
        { style: node.attrs.style || void 0 },
        model.paragraphStyles
      );
      level && node.textContent.trim() && targets.push({ label: `${"  ".repeat(level - 1)}${clip(node.textContent)}`, pos: pos + 1 });
    } else {
      if (kind === "table" && node.type.name === "table")
        return tables++, targets.push({ label: `${tables}: ${clip(node.textContent) || "\u2026"}`, pos: pos + 3 }), false;
      kind === "graphic" && node.type.name === "image" && (pictures++, targets.push({
        label: node.attrs.altText ? `${pictures}: ${clip(String(node.attrs.altText))}` : String(pictures),
        pos,
        node: true
      }));
    }
    return true;
  }), targets;
}
function goToTarget(view, target) {
  let { doc } = view.state;
  if (target.pos < 0 || target.pos > doc.content.size) return false;
  let end3 = target.to, selection = target.node ? doc.nodeAt(target.pos)?.type.name === "image" ? NodeSelection.create(doc, target.pos) : void 0 : end3 !== void 0 && end3 > target.pos && end3 <= doc.content.size ? TextSelection.between(doc.resolve(target.pos), doc.resolve(end3)) : TextSelection.near(doc.resolve(target.pos));
  return selection ? (view.dispatch(view.state.tr.setSelection(selection).scrollIntoView()), view.focus(), true) : false;
}
function selectNextObject(view) {
  let pictures = [];
  if (view.state.doc.descendants((node, pos) => {
    node.type.name === "image" && pictures.push(pos);
  }), !pictures.length) return false;
  let after = view.state.selection.to, next = pictures.find((pos) => pos >= after) ?? pictures[0];
  return view.dispatch(
    view.state.tr.setSelection(NodeSelection.create(view.state.doc, next)).scrollIntoView()
  ), view.focus(), true;
}

// src/docx/go-to-panel.ts
var KINDS = [
  ["heading", "Heading"],
  ["bookmark", "Bookmark"],
  ["table", "Table"],
  ["graphic", "Graphic"]
];
function openGoToPanel(anchor, view, model, onClose) {
  let locale = localeOf(anchor), pop = document.createElement("div");
  pop.className = "ribbon-popover go-to-panel", pop.setAttribute("role", "dialog"), pop.setAttribute("aria-label", translate(locale, "Go to"));
  let label = document.createElement("label"), text = document.createElement("span");
  text.textContent = translate(locale, "Go to what");
  let kind = document.createElement("select");
  kind.setAttribute("aria-label", translate(locale, "Go to what"));
  for (let [value, name] of KINDS) kind.append(new Option(translate(locale, name), value));
  label.append(text, kind);
  let list = document.createElement("div");
  list.className = "go-to-list", list.setAttribute("role", "listbox");
  let fill = () => {
    let targets = goToTargets(view.state.doc, model, kind.value);
    if (!targets.length) {
      let empty = document.createElement("p");
      empty.textContent = translate(locale, "Nothing to go to."), list.replaceChildren(empty);
      return;
    }
    list.replaceChildren(
      ...targets.map((target) => {
        let item = document.createElement("button");
        return item.type = "button", item.setAttribute("role", "option"), item.textContent = target.label, item.style.whiteSpace = "pre", item.addEventListener("mousedown", (event) => event.preventDefault()), item.addEventListener("click", () => {
          goToTarget(view, target), onClose();
        }), item;
      })
    );
  };
  kind.addEventListener("change", fill), pop.append(label, list), fill(), mountPopover(anchor, pop, anchor) && kind.focus();
}
function headingStyleId(model, level) {
  let styles = Object.values(model.paragraphStyles?.styles ?? {}), wanted = new RegExp(`^heading\\s*${level}$`, "i");
  return styles.find((style) => wanted.test(style.name ?? "") || wanted.test(style.id))?.id;
}
function setHeadingLevel(view, model, level) {
  if (!view.editable) return false;
  let style = level === 0 ? "" : headingStyleId(model, level);
  if (style === void 0) return false;
  let tr = view.state.tr;
  return view.state.doc.nodesBetween(view.state.selection.from, view.state.selection.to, (node, pos) => {
    node.type.name === "paragraph" && (tr = tr.setNodeAttribute(pos, "style", style));
  }), tr.docChanged ? (view.dispatch(closeHistory(tr)), true) : false;
}

// src/docx/format-painter.ts
var armed = /* @__PURE__ */ new WeakMap(), COPIED = new Set(
  ["bold", "italic", "underline", "strike", "verticalAlign", "highlight", "font", "characterStyle"].map((name) => schema.marks[name]).filter((type) => type !== void 0)
);
function sourceMarks(view) {
  let { selection, storedMarks } = view.state;
  return (selection.empty ? storedMarks ?? selection.$from.marks() : view.state.doc.nodeAt(selection.from)?.marks ?? selection.$from.marks()).filter((mark2) => COPIED.has(mark2.type));
}
function paintMarks(view, marks3, from, to) {
  let tr = view.state.tr;
  for (let type of COPIED) tr = tr.removeMark(from, to, type);
  for (let mark2 of marks3) tr = tr.addMark(from, to, mark2);
  view.dispatch(tr);
}
function toggleFormatPainter(view, onChange) {
  let existing = armed.get(view);
  if (existing)
    return existing.stop(), false;
  if (!view.editable) return false;
  let marks3 = sourceMarks(view), later = () => {
    setTimeout(apply, 0);
  }, apply = () => {
    if (!armed.has(view)) return;
    let { from, to, empty } = view.state.selection;
    empty || (paintMarks(view, marks3, from, to), stop());
  }, cancel = (event) => {
    event.key === "Escape" && stop();
  }, stop = () => {
    view.dom.removeEventListener("mouseup", later), view.dom.removeEventListener("keyup", keyup), view.dom.removeEventListener("keydown", cancel), view.dom.classList.remove("dve-painting"), armed.delete(view), onChange(false);
  }, keyup = (event) => {
    event.key.startsWith("Arrow") && event.shiftKey && later();
  };
  return view.dom.addEventListener("mouseup", later), view.dom.addEventListener("keyup", keyup), view.dom.addEventListener("keydown", cancel), view.dom.classList.add("dve-painting"), armed.set(view, { marks: marks3, stop }), onChange(true), true;
}
function withHeaderFooterDistance(model, index, kind, inches) {
  let sections = sectionsOf(model);
  if (!Number.isFinite(inches) || inches < 0 || inches > 22 || !sections[index]) return model;
  let key3 = kind === "header" ? "headerDistanceTwips" : "footerDistanceTwips", distance = twips(Math.round(inches * 1440));
  return (sections[index][key3] ?? 720) === distance ? model : {
    ...model,
    sections: sections.map(
      (section3, i) => i === index ? { ...section3, [key3]: distance } : section3
    )
  };
}
function routeRibbonAction(core, action, opener) {
  if (action.type === "macros") {
    core.vba.open("macros");
    return;
  }
  if ((action.type === "formatDialog" && action.kind === "tableProperties" || action.type === "tableTab" && action.key === "margins") && opener?.closest(".ribbon-overflow-panel") && (opener = core.shell.toolbar?.querySelector(
    '.ribbon-overflow-button[aria-expanded="true"]'
  ) ?? void 0, closeRibbonOverflow()), action.type === "view") {
    core.pages.setViewMode(action.value);
    return;
  }
  if (action.type === "outline") {
    core.pages.views.run(action);
    return;
  }
  if (core.pages.viewMode === "read") return;
  if (action.type === "compareDocuments") {
    let generation = core.loadGeneration;
    import('./compare-dialog-GT2D6FXU.js').then(({ openCompareDialog }) => {
      generation === core.loadGeneration && core.element.isConnected && openCompareDialog(core);
    }).catch((error) => core.host.reportError(error));
    return;
  }
  if (action.type === "references") {
    if (referencesReason(core, action.key)) return;
    core.mailings?.stopPreview();
    let generation = core.loadGeneration, view = core.view, selection = view?.state.selection;
    Promise.all([import('./controller-KP4Y2IJ5.js'), loadWordReferences()]).then(([{ runReferences }, references]) => {
      view && view === core.view && generation === core.loadGeneration && selection?.eq(view.state.selection) && !referencesReason(core, action.key) && runReferences(references, core, view, action.key);
    }).catch((error) => core.host.reportError(error));
    return;
  }
  if (action.type === "tableTab") {
    let generation = core.loadGeneration, view = core.targetView(), selection = view?.state.selection;
    Promise.all([import('./table-tab-actions-GEQPBHVS.js'), loadWordTableTools()]).then(([{ runTableTabAction }, tools]) => {
      generation === core.loadGeneration && view === core.targetView() && view?.state.selection === selection && runTableTabAction(core, action, tools, opener);
    }).catch((error) => core.host.reportError(error));
    return;
  }
  if (action.type === "mailings") {
    if (core.loading || !core.host.canEditOutsideBody()) return;
    let generation = core.loadGeneration, view = core.view;
    import('./controller-Z4EWYARI.js').then(({ MailingsController }) => {
      if (!(view !== core.view || generation !== core.loadGeneration))
        return (core.mailings ??= new MailingsController(core)).run(action.key, opener);
    }).catch((error) => core.host.reportError(error));
    return;
  }
  if (core.mailings?.stopPreview(), action.type === "arrange") {
    let target2 = core.targetView(), state = target2?.state;
    import('./arrange-controller-HWL673RG.js').then(({ runArrange }) => {
      target2 && state && target2 === core.targetView() && !target2.isDestroyed && target2.state.doc === state.doc && target2.state.selection.eq(state.selection) && runArrange(core, target2, action);
    }).catch(core.host.reportError);
    return;
  }
  let { inserts, pages, parts, shell } = core;
  if (action.type === "documentDesign") {
    openDesignMenu(core, action.menu).catch(core.host.reportError);
    return;
  }
  if (action.type === "help") {
    core.element.ownerDocument.defaultView?.open(
      "https://christophervr.github.io/ooxml/docx/",
      "_blank",
      "noopener,noreferrer"
    );
    return;
  }
  if (action.type === "chart" && action.key === "format") {
    shell.chartFormat?.open(action.target);
    return;
  }
  if (action.type === "draw") {
    loadDrawTab(core).then((draw) => draw.handleDrawAction(core, action));
    return;
  }
  if (inserts.handle(action)) return;
  let target = core.targetView();
  if (action.type === "history" && parts.usesBodyHistory())
    parts.runHistory(action.key);
  else if (action.type === "clipboard") {
    if (!target || action.key !== "copy" && !target.editable || action.key !== "paste" && core.viewOptions.customization.blockCopy) return;
    (action.key === "paste" ? pasteClipboard(target, action.plainText) : copyOrCut(target, action.key)).then((ok) => {
      ok || emit(core.element, "document-warning", translate(core.locale, "menu.clipboardDenied"));
    });
  } else if (action.type === "underline" && target?.editable && !core.readOnly)
    applyFontFormat(target, { underline: action.value }), focusView(target);
  else if (action.type === "search") shell.searchPanel?.open(action.focus);
  else if (action.type === "selectAll" && target)
    selectAll(target.state, target.dispatch), focusView(target);
  else if (action.type === "formatPainter" && target)
    toggleFormatPainter(
      target,
      (on2) => shell.toolbar?.querySelector('[aria-label="Format painter"], [data-localearialabel="Format painter"]')?.setAttribute("aria-pressed", String(on2))
    );
  else if (action.type === "headerFooterLink") parts.toggleLink();
  else if (action.type === "headerFooterPosition") {
    let context = parts.headerFooterContext();
    if (!context || !core.view?.editable || core.readOnly || core.collab.client) return;
    let next = withHeaderFooterDistance(core.model, context.index, action.kind, action.inches);
    next !== core.model && core.view.dispatch(
      closeHistory(core.view.state.tr).setDocAttribute(
        "sections",
        sectionLayoutJson(next.sections)
      )
    );
  } else if (action.type === "headerFooterClose")
    parts.closeHeaderFooter(shell.canvas, shell.paper);
  else if (action.type === "headerFooterNavigate")
    parts.navigate(action.target, shell.canvas, shell.paper);
  else if (action.type === "formatDialog") core.formatDialogs.open(action.kind, opener);
  else if (action.type === "insertParts" || action.type === "quickPart" || action.type === "headerFooterRemove" || action.type === "headerFooterEdit" || action.type === "headerFooter" && action.design && action.design !== "blank")
    import('./insert-parts-open-MBEHLDLN.js').then((m) => m.insertPartsAction(core, action, opener));
  else if (action.type === "pageNumber" || action.type === "headerFooter")
    (action.type === "pageNumber" ? pages.insertPageNumber(
      action.position,
      action.align,
      action.style,
      parts.activeHeaderFooterSlot()
    ) : pages.insertHeaderFooter(action.kind, action.slot)) && parts.render(shell.canvas, shell.paper, true);
  else if (action.type === "coverPage" && target) {
    let title = Object.values(core.model.paragraphStyles?.styles ?? {}).find(
      (style) => style.id === "Title" || style.name === "Title"
    );
    insertCoverPage(
      target,
      {
        title: translate(core.locale, "Document title"),
        subtitle: translate(core.locale, "Document subtitle"),
        author: core.reviewAuthor,
        date: new Intl.DateTimeFormat(core.locale, { dateStyle: "long" }).format(/* @__PURE__ */ new Date())
      },
      title?.id
    ), focusView(target);
  } else if (action.type === "shapePicker" && target) {
    let anchor = shell.toolbar?.querySelector(
      '[aria-label="Shapes"], [data-localearialabel="Shapes"]'
    );
    anchor && openShapePicker(
      anchor,
      (preset) => {
        inserts.shapeTool.arm(preset), focusView(target);
      },
      closeRibbonPopover
    );
  } else if (action.type === "tablePicker" && target) {
    let anchor = shell.toolbar?.querySelector(
      '[aria-label="Insert table"], [data-localearialabel="Insert table"]'
    );
    anchor && openTablePicker(
      anchor,
      (rows, columns) => {
        runRibbonCommand(target, { type: "table", rows, columns }, core.collab.ids), focusView(target);
      },
      closeRibbonPopover
    );
  } else if (action.type === "goTo" && target) {
    let anchor = shell.toolbar?.querySelector(
      '[aria-label="Find options"], [data-localearialabel="Find options"]'
    );
    anchor && openGoToPanel(anchor, target, core.model, closeRibbonPopover);
  } else if (action.type === "selectObjects" && target)
    selectNextObject(target);
  else if (action.type === "addText" && target)
    setHeadingLevel(target, core.model, action.level) || emit(core.element, "document-warning", "This document has no heading styles to apply."), focusView(target);
  else if (action.type === "readAloud" && target)
    readAloudAvailable() ? core.readAloud.toggle() : emit(core.element, "document-warning", "This browser cannot read text aloud.");
  else if (action.type === "zoomFit") pages.zoomTo(action.mode);
  else if (action.type === "wordCount") {
    let anchor = shell.toolbar?.querySelector(
      '[aria-label="Word count"], [data-localearialabel="Word count"]'
    );
    anchor && target && showWordCount(anchor, target, core.locale);
  } else action.type === "spelling" && target ? (target.dom.spellcheck = !target.dom.spellcheck, syncSpellingButton(shell.toolbar, target)) : action.type === "navigation" ? (shell.headings?.setOpen(!shell.headings.isOpen), core.refreshControls()) : action.type === "thumbnails" ? core.element.toggleAttribute("show-thumbnails", !core.viewOptions.showThumbnails) : action.type === "zoom" ? pages.setZoom(action.value) : action.type === "list" && target ? (runListAction(target, action.key, core.model), focusView(target)) : action.type === "print" ? pages.print() : action.type === "insertNote" ? parts.insertNote(action.kind, shell.canvas, shell.paper) : action.type === "convertNotes" ? parts.convertNotes(action.selection) : action.type === "page" ? pages.changePageSetup(action.key, action.value) : action.type === "sectionBreak" ? pages.insertSectionBreak(action.kind) : action.type === "evenOddHeaders" ? pages.toggleEvenOddHeaders() : action.type === "pageColor" ? pages.setPageColor(action.value, action.theme) : action.type === "hyphenation" ? pages.setHyphenation(action.value) : action.type === "suppressLineNumbers" && target ? (applyParagraphFormat(target, {
    suppressLineNumbers: readParagraphFormat(target.state, core.model).suppressLineNumbers !== true
  }), pages.syncControls(), focusView(target)) : action.type === "reviewDisplay" ? core.setReviewDisplay(action.value) : action.type === "reviewMarkup" ? core.setReviewMarkup(action.value) : action.type === "review" ? shell.review?.handleReview(action.key) : action.type === "comments" ? shell.review?.handleComments(action.key) : target && (runRibbonCommand(target, action, core.collab.ids), focusView(target));
}
function moveFor(event) {
  let word = event.ctrlKey || event.altKey;
  switch (event.key) {
    case "ArrowLeft":
      return { direction: "backward", granularity: word ? "word" : "character" };
    case "ArrowRight":
      return { direction: "forward", granularity: word ? "word" : "character" };
    case "ArrowUp":
      return { direction: "backward", granularity: "line" };
    case "ArrowDown":
      return { direction: "forward", granularity: "line" };
    case "Home":
      return {
        direction: "backward",
        granularity: event.ctrlKey ? "documentboundary" : "lineboundary"
      };
    case "End":
      return {
        direction: "forward",
        granularity: event.ctrlKey ? "documentboundary" : "lineboundary"
      };
    default:
      return;
  }
}
function attachSurfaceNavigation(core) {
  let canvas = core.shell.canvas;
  if (!canvas) return () => {
  };
  let doc = canvas.ownerDocument;
  canvas.tabIndex = -1;
  let domSelection = () => core.view?.root?.getSelection?.() ?? doc.getSelection(), ends = () => {
    let selection = domSelection();
    if (!selection) return;
    if (selection.anchorNode && selection.anchorNode === selection.focusNode) {
      let root2 = core.view?.root;
      if (!(root2 instanceof ShadowRoot) || root2.host !== selection.anchorNode)
        return {
          anchor: selection.anchorNode,
          anchorOffset: selection.anchorOffset,
          focus: selection.focusNode,
          focusOffset: selection.focusOffset
        };
    }
    let root = core.view?.root, composed = selection.getComposedRanges;
    if (root instanceof ShadowRoot && typeof composed == "function") {
      let range = composed.call(selection, { shadowRoots: [root] })[0];
      if (range)
        return {
          anchor: range.startContainer,
          anchorOffset: range.startOffset,
          focus: range.endContainer,
          focusOffset: range.endOffset
        };
    }
    return {
      anchor: selection.anchorNode,
      anchorOffset: selection.anchorOffset,
      focus: selection.focusNode,
      focusOffset: selection.focusOffset
    };
  }, mirror = () => {
    let view = core.view;
    if (!view || view.isDestroyed || view.editable || core.pages.viewMode === "read") return;
    let found = ends();
    if (!(!found?.anchor || !found.focus) && !(!view.dom.contains(found.anchor) || !view.dom.contains(found.focus)))
      try {
        let $anchor = view.state.doc.resolve(view.posAtDOM(found.anchor, found.anchorOffset)), $head = view.state.doc.resolve(view.posAtDOM(found.focus, found.focusOffset)), next = TextSelection.between($anchor, $head);
        if (next.eq(view.state.selection)) return;
        view.dispatch(view.state.tr.setSelection(next));
      } catch {
      }
  };
  doc.addEventListener("selectionchange", mirror);
  let onKeyDown = (event) => {
    let view = core.view;
    if (!view || view.isDestroyed || view.editable || event.defaultPrevented || event.target !== canvas && !view.dom.contains(event.target)) return;
    let selection = domSelection();
    if (!selection) return;
    if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === "a") {
      selection.selectAllChildren(view.dom), event.preventDefault();
      return;
    }
    let move = moveFor(event);
    !move || event.metaKey || typeof selection.modify != "function" || (view.dom.contains(ends()?.anchor ?? null) || (selection.selectAllChildren(view.dom), selection.collapseToStart()), selection.modify(event.shiftKey ? "extend" : "move", move.direction, move.granularity), event.preventDefault(), mirror());
  }, onMouseDown = () => {
    let view = core.view;
    !view || view.isDestroyed || view.editable || canvas.focus({ preventScroll: true });
  };
  return canvas.addEventListener("mousedown", onMouseDown), canvas.addEventListener("keydown", onKeyDown), () => {
    doc.removeEventListener("selectionchange", mirror), canvas.removeEventListener("mousedown", onMouseDown), canvas.removeEventListener("keydown", onKeyDown);
  };
}

// src/docx/page-navigator.ts
var THUMBNAIL_WIDTH = 120, EAGER_LIMIT = 20, DEFAULT_PAGE = { width: 816, height: 1056 }, PageNavigator = class {
  constructor(host) {
    this.host = host;
    this.element = document.createElement("aside"), this.element.className = "dve-pages-rail", this.element.hidden = true;
    let head = document.createElement("div");
    head.className = "dve-pages-head", this.closeButton.type = "button", this.closeButton.className = "dve-pages-close", this.closeButton.textContent = "\xD7", this.closeButton.addEventListener("click", () => host.close()), head.append(this.heading, this.closeButton), this.message.className = "dve-pages-message", this.message.setAttribute("role", "status"), this.list.className = "dve-pages-list", this.list.setAttribute("role", "listbox"), this.list.setAttribute("aria-orientation", "vertical"), this.list.addEventListener("click", (event) => {
      let index = this.indexOf(event.target);
      index >= 0 && host.goTo(index + 1);
    }), this.list.addEventListener("keydown", (event) => this.onKey(event)), this.element.append(head, this.message, this.list), this.render();
  }
  host;
  element;
  heading = document.createElement("span");
  closeButton = document.createElement("button");
  message = document.createElement("p");
  list = document.createElement("div");
  thumbs = [];
  observer;
  open = false;
  built = -1;
  marked = 0;
  labels = "";
  state = { active: false, status: null, locale: "en" };
  get isOpen() {
    return this.open;
  }
  get pageCount() {
    return this.thumbs.length;
  }
  /** The 1-based page currently marked, or 0 when no thumbnails exist. */
  get currentPage() {
    return this.thumbs.findIndex((thumb) => thumb.option.getAttribute("aria-selected") === "true") + 1;
  }
  setOpen(open2) {
    this.open = open2, this.element.hidden = !open2, this.render();
  }
  /** Called after every layout, scroll and locale change; cheap when nothing moved. */
  sync(state) {
    this.state = state, this.render();
  }
  render() {
    let { active: active2, status, locale } = this.state, ready = active2 && status !== null && status.total > 0;
    if (this.relabelChrome(locale, active2, ready), !this.open || !ready) {
      this.thumbs.length && this.clear();
      return;
    }
    let version = this.host.version();
    (version !== this.built || this.thumbs.length !== status.total) && this.rebuild(version);
    let labels2 = `${locale}:${status.total}`;
    labels2 !== this.labels && this.relabelThumbs(locale, status.total), this.labels = labels2, this.mark(status.current);
  }
  relabelChrome(locale, active2, ready) {
    let title = translate(locale, "Page thumbnails");
    this.element.setAttribute("aria-label", title), this.list.setAttribute("aria-label", title), this.heading.textContent = translate(locale, "Pages");
    let close2 = translate(locale, "Close page thumbnails");
    this.closeButton.setAttribute("aria-label", close2), this.closeButton.title = close2, this.message.textContent = ready ? "" : translate(locale, active2 ? "nav.noPages" : "nav.needsPrintLayout"), this.message.hidden = ready, this.list.hidden = !ready, this.element.title = ready ? translate(locale, "nav.approximate") : "";
  }
  relabelThumbs(locale, total) {
    this.thumbs.forEach(
      ({ option }, index) => option.setAttribute("aria-label", formatPageStatus(locale, index + 1, total))
    );
  }
  clear() {
    this.observer?.disconnect(), this.thumbs = [], this.built = -1, this.marked = 0, this.labels = "", this.list.replaceChildren();
  }
  rebuild(version) {
    if (this.clear(), this.built = version, this.thumbs = this.host.pages().map((source, index) => this.createThumb(source, index)), this.list.replaceChildren(...this.thumbs.map((thumb) => thumb.option)), typeof IntersectionObserver > "u") {
      this.thumbs.slice(0, EAGER_LIMIT).forEach((thumb) => this.draw(thumb));
      return;
    }
    this.observer = new IntersectionObserver(
      (entries) => {
        for (let entry of entries) {
          let thumb = this.thumbs.find((item) => item.option === entry.target);
          thumb && (entry.isIntersecting ? this.draw(thumb) : thumb.sheet.replaceChildren());
        }
      },
      { root: this.list, rootMargin: "300px 0px" }
    );
    for (let thumb of this.thumbs) this.observer.observe(thumb.option);
  }
  createThumb(source, index) {
    let width = parseFloat(source.style.width) || DEFAULT_PAGE.width, height = parseFloat(source.style.height) || DEFAULT_PAGE.height, scale = THUMBNAIL_WIDTH / width, option = document.createElement("div");
    option.className = "dve-page-thumb", option.setAttribute("role", "option"), option.dataset.page = String(index + 1), option.tabIndex = -1;
    let sheet = document.createElement("div");
    sheet.className = "dve-page-thumb-sheet", sheet.setAttribute("aria-hidden", "true"), sheet.style.width = `${THUMBNAIL_WIDTH}px`, sheet.style.height = `${Math.round(height * scale)}px`;
    let number2 = document.createElement("span");
    return number2.className = "dve-page-thumb-number", number2.setAttribute("aria-hidden", "true"), number2.textContent = String(index + 1), option.append(sheet, number2), { option, sheet, source, scale };
  }
  draw({ sheet, source, scale }) {
    if (sheet.firstChild) return;
    let clone = this.host.pageSnapshot?.(Number(source.dataset.pageIndex)) ?? source.cloneNode(true);
    clone.removeAttribute("id");
    for (let node of clone.querySelectorAll("[id]")) node.removeAttribute("id");
    clone.inert = true, Object.assign(clone.style, { transformOrigin: "0 0", transform: `scale(${scale})` }), sheet.replaceChildren(clone);
  }
  hasFocus() {
    let root = this.element.getRootNode(), active2 = root instanceof ShadowRoot || root instanceof Document ? root.activeElement : null;
    return active2 !== null && this.list.contains(active2);
  }
  /** Highlights `page` and, unless focus is inside the rail, makes it the tab stop and scrolls to it. */
  mark(page) {
    if (page === this.marked || (this.marked = page, this.thumbs.forEach(
      ({ option: option2 }, index) => option2.setAttribute("aria-selected", String(index + 1 === page))
    ), this.hasFocus())) return;
    this.setStop(page - 1);
    let option = this.thumbs[page - 1]?.option;
    option && this.reveal(option);
  }
  setStop(index) {
    this.thumbs.forEach(({ option }, i) => {
      option.tabIndex = i === index ? 0 : -1;
    });
  }
  /** Scrolls only the rail's own list, never an ancestor (`scrollIntoView` would move the page). */
  reveal(option) {
    let { list } = this;
    option.offsetTop < list.scrollTop ? list.scrollTop = option.offsetTop - 8 : option.offsetTop + option.offsetHeight > list.scrollTop + list.clientHeight && (list.scrollTop = option.offsetTop + option.offsetHeight - list.clientHeight + 8);
  }
  indexOf(target) {
    let option = target instanceof Element ? target.closest('[role="option"]') : null;
    return this.thumbs.findIndex((thumb) => thumb.option === option);
  }
  onKey(event) {
    let index = this.indexOf(event.target);
    if (index < 0) return;
    if (event.key === "Enter" || event.key === " ") {
      event.preventDefault(), this.host.goTo(index + 1);
      return;
    }
    let last = this.thumbs.length - 1, next = event.key === "ArrowDown" ? Math.min(last, index + 1) : event.key === "ArrowUp" ? Math.max(0, index - 1) : event.key === "Home" ? 0 : event.key === "End" ? last : -1;
    if (next < 0) return;
    event.preventDefault(), this.setStop(next);
    let thumb = this.thumbs[next];
    thumb && (thumb.option.focus({ preventScroll: true }), this.reveal(thumb.option));
  }
};

// src/docx/navigation-results.ts
var navigationResultsStyle = ".dve-nav-search{display:flex;flex-direction:column;gap:6px;padding:0 12px 8px}.dve-nav-search input{box-sizing:border-box;width:100%;height:29px;padding:4px 7px;border:1px solid var(--line,#ddd);border-radius:3px;background:var(--surface,#fff);color:var(--ink,#222);font:inherit}.dve-nav-results-status{color:var(--muted,#666);font-size:12px}.dve-nav-results{overflow:auto;flex:1;margin:0;padding:4px 8px;list-style:none}.dve-nav-results[hidden],.dve-nav-results-status[hidden]{display:none}.dve-nav-result{display:block;width:100%;margin:0 0 4px;padding:6px 8px;border:1px solid transparent;border-radius:3px;background:none;color:inherit;font:inherit;text-align:left;cursor:pointer}.dve-nav-result:hover{background:var(--hover,#f2f4f7)}.dve-nav-result[aria-current=true]{border-color:var(--blue,#1769aa);background:var(--blue-soft,#e5f0fc)}.dve-nav-result-story{display:block;color:var(--muted,#666);font-size:11px}.dve-nav-result strong{font-weight:700}@media (forced-colors:active){.dve-nav-result[aria-current=true],.dve-nav-result[aria-current=true] .dve-nav-result-story{forced-color-adjust:none;border-color:Highlight;background:Highlight;color:HighlightText}}", NavigationResults = class {
  constructor(getView, stories, changed) {
    this.changed = changed;
    this.controller = new SearchController(getView, stories), this.element.className = "dve-nav-search", this.input.type = "search", this.input.className = "dve-nav-search-input", this.input.addEventListener("input", () => {
      this.refresh(this.locale), this.changed();
    }), this.input.addEventListener("keydown", (event) => {
      event.key === "Enter" && (event.preventDefault(), this.controller[event.shiftKey ? "findPrevious" : "findNext"](), this.render());
    }), this.status.className = "dve-nav-results-status", this.status.setAttribute("role", "status"), this.list.className = "dve-nav-results", this.list.addEventListener("click", (event) => {
      let item = event.target instanceof Element ? event.target.closest(".dve-nav-result") : null;
      item && (this.controller.selectResult(Number(item.dataset.index)), this.render());
    }), this.element.append(this.input, this.status), this.setLocale("en");
  }
  changed;
  element = document.createElement("div");
  /** The list, placed by the pane where its headings tree goes. */
  list = document.createElement("ul");
  input = document.createElement("input");
  status = document.createElement("p");
  controller;
  locale = "en";
  signature = "";
  /** Whether the search box holds a query, so the list stands in for the headings. */
  get active() {
    return this.input.value !== "";
  }
  setLocale(locale) {
    this.locale = locale;
    let label = translate(locale, "Search document");
    this.input.setAttribute("aria-label", label), this.input.placeholder = label, this.list.setAttribute("aria-label", translate(locale, "Results"));
  }
  /** Searches again (the document or the query changed) and redraws the list. */
  refresh(locale) {
    locale !== this.locale && this.setLocale(locale), this.controller.search(this.input.value), this.render();
  }
  render() {
    let active2 = this.active;
    this.status.hidden = this.list.hidden = !active2;
    let { count, active: current2 } = this.controller.status;
    this.status.textContent = count ? count === 1 ? translate(this.locale, "1 result") : translateTemplate(this.locale, "{count} results", { count }) : translate(this.locale, "No matches");
    let results = active2 ? this.controller.results() : [], signature = `${this.locale}|${JSON.stringify(results)}`;
    if (signature !== this.signature) {
      this.signature = signature;
      let focused = this.list.querySelector(".dve-nav-result:focus")?.dataset.index;
      this.list.replaceChildren(...results.map((result) => this.item(result))), focused !== void 0 && this.list.querySelector(`.dve-nav-result[data-index="${focused}"]`)?.focus();
    }
    for (let button2 of this.list.querySelectorAll(".dve-nav-result"))
      button2.setAttribute("aria-current", String(Number(button2.dataset.index) === current2 - 1));
  }
  item(result) {
    let item = document.createElement("li"), button2 = document.createElement("button");
    if (button2.type = "button", button2.className = "dve-nav-result", button2.dataset.index = String(result.index), result.story.kind !== "main") {
      let story = document.createElement("span");
      story.className = "dve-nav-result-story", story.textContent = storyLabel(this.locale, result.story), button2.append(story);
    }
    let match = document.createElement("strong");
    return match.textContent = result.text, button2.append(result.before, match, result.after), item.append(button2), item;
  }
};

// src/docx/heading-navigator.ts
var HeadingNavigator = class {
  constructor(host) {
    this.host = host;
    this.element.className = "dve-heading-rail", this.element.hidden = true;
    let style = document.createElement("style");
    style.textContent = `.dve-heading-rail{flex:0 0 230px;min-width:0;max-width:35vw;display:flex;flex-direction:column;background:var(--surface,#fff);border-right:1px solid var(--line,#ddd);font:13px/1.4 'Segoe UI',sans-serif;color:var(--ink,#222)}
		.dve-heading-rail[hidden]{display:none}.dve-heading-head{display:flex;justify-content:space-between;align-items:center;padding:12px}.dve-heading-head button{border:0;background:none;color:inherit;font-size:20px;cursor:pointer}.dve-heading-tree{overflow:auto;padding:4px 8px;flex:1}.dve-heading-item{display:flex;align-items:center;gap:4px;min-height:32px;border-radius:3px;padding:3px 5px;cursor:pointer;outline-offset:-2px}.dve-heading-item[hidden]{display:none}.dve-heading-item:hover{background:var(--hover,#f2f4f7)}.dve-heading-item[aria-selected=true]{background:var(--blue-soft,#e5f0fc);color:var(--blue,#1769aa)}.dve-heading-toggle{border:0;background:none;color:inherit;flex:0 0 16px;padding:0;cursor:pointer}.dve-heading-text{overflow:hidden;text-overflow:ellipsis;white-space:nowrap}.dve-heading-empty{padding:0 12px;color:var(--muted,#666)}`;
    let head = document.createElement("div");
    if (head.className = "dve-heading-head", this.closeButton.type = "button", this.closeButton.textContent = "\xD7", this.closeButton.addEventListener("click", () => host.close()), head.append(this.title, this.closeButton), this.tree.className = "dve-heading-tree", this.tree.setAttribute("role", "tree"), this.empty.className = "dve-heading-empty", this.empty.setAttribute("role", "status"), this.tree.addEventListener("keydown", (event) => this.onKey(event)), this.element.addEventListener("keydown", (event) => {
      event.key !== "Escape" || event.defaultPrevented || event.isComposing || (event.preventDefault(), event.stopPropagation(), host.close());
    }), this.element.append(style, head, this.empty, this.tree), host.stories) {
      let results = new NavigationResults(
        () => host.view(),
        host.stories,
        () => this.showResults()
      );
      this.results = results, style.textContent += navigationResultsStyle, head.after(results.element), this.tree.after(results.list), this.showResults();
    }
  }
  host;
  element = document.createElement("aside");
  title = document.createElement("strong");
  closeButton = document.createElement("button");
  tree = document.createElement("div");
  empty = document.createElement("p");
  collapsed = /* @__PURE__ */ new Set();
  locale = "en";
  entries = [];
  selected = -1;
  results;
  /** The Results list replaces the headings while the search box holds a query. */
  showResults() {
    let results = this.results?.active ?? false;
    this.tree.hidden = results, this.empty.hidden = results || this.entries.length > 0;
  }
  get isOpen() {
    return !this.element.hidden;
  }
  setOpen(open2) {
    this.element.hidden = !open2, open2 && this.sync(this.locale);
  }
  lastSyncedModel;
  lastSyncedLabels = "";
  sync(locale) {
    if (this.locale = locale, !this.isOpen) return;
    let model = this.host.model(), labels2 = [
      translate(locale, "Navigation pane"),
      translate(locale, "Headings"),
      translate(locale, "Close navigation pane"),
      translate(locale, "Apply a heading style to see document headings here."),
      translate(locale, "Expand heading"),
      translate(locale, "Collapse heading")
    ], signature = labels2.join("|"), labelsChanged = signature !== this.lastSyncedLabels;
    if (labelsChanged) {
      let [pane, headings, close2, empty] = labels2;
      this.element.setAttribute("aria-label", pane), this.title.textContent = headings, this.tree.setAttribute("aria-label", headings), this.closeButton.setAttribute("aria-label", close2), this.empty.textContent = empty, this.lastSyncedLabels = signature;
    }
    if (model !== this.lastSyncedModel || labelsChanged) {
      this.lastSyncedModel = model;
      let nextEntries = tocEntries(model, ' TOC \\o "1-9" '), same = !labelsChanged && nextEntries.length === this.entries.length && nextEntries.every((entry, i) => {
        let prev = this.entries[i];
        return prev !== void 0 && prev.blockId === entry.blockId && prev.level === entry.level && prev.text === entry.text;
      });
      this.entries = nextEntries, this.empty.hidden = this.entries.length > 0, same || this.rebuild();
    }
    this.results && (this.results.refresh(locale), this.showResults()), this.mark();
  }
  rebuild() {
    let focused = this.tree.querySelector("[role=treeitem]:focus")?.dataset.id;
    this.tree.replaceChildren(
      ...this.entries.map((entry, index) => {
        let item = document.createElement("div");
        item.className = "dve-heading-item", item.dataset.id = entry.blockId, item.dataset.index = String(index), item.setAttribute("role", "treeitem"), item.setAttribute("aria-level", String(entry.level)), item.style.paddingLeft = `${5 + (entry.level - 1) * 14}px`, item.tabIndex = -1;
        let toggle = document.createElement("button");
        toggle.type = "button", toggle.className = "dve-heading-toggle", toggle.tabIndex = -1, (this.entries[index + 1]?.level ?? 0) > entry.level ? (item.setAttribute("aria-expanded", String(!this.collapsed.has(entry.blockId))), toggle.addEventListener("click", (event) => {
          event.stopPropagation(), this.toggle(index);
        })) : (toggle.disabled = true, toggle.setAttribute("aria-hidden", "true"));
        let text = document.createElement("span");
        return text.className = "dve-heading-text", text.textContent = entry.text, item.title = entry.text, item.append(toggle, text), item.addEventListener("click", () => this.host.goTo(entry.blockId)), item;
      })
    ), this.updateVisibility(), focused && this.items().find((item) => item.dataset.id === focused)?.focus();
  }
  items() {
    return [...this.tree.querySelectorAll("[role=treeitem]")];
  }
  toggle(index) {
    let entry = this.entries[index];
    !entry || !this.items()[index]?.hasAttribute("aria-expanded") || (this.collapsed.has(entry.blockId) ? this.collapsed.delete(entry.blockId) : this.collapsed.add(entry.blockId), this.updateVisibility(), this.mark());
  }
  updateVisibility() {
    let hiddenBelow = 10;
    this.items().forEach((item, index) => {
      let entry = this.entries[index];
      entry.level <= hiddenBelow && (hiddenBelow = 10), item.hidden = entry.level > hiddenBelow;
      let collapsed = this.collapsed.has(entry.blockId);
      if (!item.hidden && collapsed && (hiddenBelow = entry.level), item.hasAttribute("aria-expanded")) {
        item.setAttribute("aria-expanded", String(!collapsed));
        let toggle = item.querySelector("button");
        toggle.textContent = collapsed ? "\u25B8" : "\u25BE", toggle.setAttribute(
          "aria-label",
          translate(this.locale, collapsed ? "Expand heading" : "Collapse heading")
        );
      }
    });
  }
  mark() {
    let view = this.host.view(), currentId = "", ids = new Set(this.entries.map((entry) => entry.blockId));
    view?.state.doc.forEach((node, pos) => {
      pos <= view.state.selection.from && ids.has(String(node.attrs.id)) && (currentId = String(node.attrs.id));
    }), this.selected = this.entries.findIndex((entry) => entry.blockId === currentId);
    let items = this.items(), stop = items[this.selected];
    (!stop || stop.hidden) && (stop = items.find((item) => !item.hidden)), items.forEach((item, index) => {
      item.setAttribute("aria-selected", String(index === this.selected)), item.tabIndex = item === stop ? 0 : -1;
    });
  }
  onKey(event) {
    let item = event.target instanceof Element ? event.target.closest("[role=treeitem]") : null;
    if (!item) return;
    let index = Number(item.dataset.index);
    if (event.key === "Enter" || event.key === " ") {
      event.preventDefault(), this.host.goTo(this.entries[index].blockId);
      return;
    }
    if (event.key === "ArrowLeft" || event.key === "ArrowRight") {
      let expanded = item.getAttribute("aria-expanded");
      expanded === "true" && event.key === "ArrowLeft" || expanded === "false" && event.key === "ArrowRight" ? this.toggle(index) : event.key === "ArrowLeft" ? this.items().slice(0, index).reverse().find(
        (parent) => !parent.hidden && Number(parent.getAttribute("aria-level")) < Number(item.getAttribute("aria-level"))
      )?.focus() : expanded === "true" && this.items()[index + 1]?.focus(), event.preventDefault();
      return;
    }
    let visible = this.items().filter((entry) => !entry.hidden), at = visible.indexOf(item), next = event.key === "ArrowDown" ? Math.min(visible.length - 1, at + 1) : event.key === "ArrowUp" ? Math.max(0, at - 1) : event.key === "Home" ? 0 : event.key === "End" ? visible.length - 1 : -1;
    next >= 0 && (event.preventDefault(), visible[next]?.focus());
  }
};

// src/docx/customization-apply.ts
function setWordCustomization(core, value) {
  let { viewOptions } = core;
  value !== viewOptions.customizationInput && (core.reportReadOnly(() => {
    viewOptions.customizationInput = value, viewOptions.customization = resolveWordCustomization(value);
  }), applyViewOptions(core), core.shell.chrome?.applyCustomization(), viewOptions.customization.forceTrackChanges && core.view && (core.collab.active || enforceTracking(core.view), core.refreshControls()));
}
function wordRegionContext(core, region) {
  return {
    region,
    editor: core.element,
    fileName: core.element.fileName,
    locale: core.locale,
    canEdit: !core.readOnly,
    close: () => core.shell.chrome?.closeBackstage()
  };
}
var clamp = (value, low, high) => Math.min(Math.max(value, low), Math.max(low, high));
function attachCanvasClick(core) {
  let canvas = core.shell.canvas;
  if (!canvas) return;
  let editable2 = () => {
    let view = core.view;
    return view && !view.isDestroyed && view.editable && !core.readOnly && core.targetView() === view ? view : void 0;
  };
  canvas.addEventListener("pointerdown", (event) => {
    let view = editable2();
    if (!view || event.button !== 0 || event.target !== canvas && event.target !== core.shell.paper) return;
    let frame = canvas.getBoundingClientRect();
    if (event.clientX - frame.left >= canvas.clientWidth || event.clientY - frame.top >= canvas.clientHeight)
      return;
    if (core.pages.viewMode === "print") {
      core.shell.printEditing?.selectNearest(event.clientX, event.clientY) && event.preventDefault();
      return;
    }
    let box = view.dom.getBoundingClientRect(), found = view.posAtCoords({
      left: clamp(event.clientX, box.left + 1, box.right - 1),
      top: clamp(event.clientY, box.top + 1, box.bottom - 1)
    });
    found && (event.preventDefault(), view.dispatch(
      view.state.tr.setSelection(TextSelection.near(view.state.doc.resolve(found.pos)))
    ), view.focus());
  });
  let armed2 = 0;
  canvas.addEventListener(
    "pointerdown",
    (event) => {
      let target = event.target instanceof Element ? event.target : null;
      armed2 = editable2() && event.button === 0 && !target?.closest('[data-read-only="true"]') ? Date.now() + 1e3 : 0;
    },
    { capture: true }
  ), canvas.addEventListener("focus", (event) => {
    event.target === canvas && Date.now() < armed2 && editable2()?.focus();
  }), attachPictureDrop(canvas, {
    editableView: editable2,
    placeCaret: (x, y) => core.pages.viewMode === "print" && !!core.shell.printEditing?.selectNearest(x, y),
    insert: (file) => core.inserts.insertPictureFile(file)
  });
}
var TABLE_ITEMS = [
  ["rowBefore", "Insert row above"],
  ["rowAfter", "Insert row below"],
  ["deleteRow", "Delete row"],
  ["columnBefore", "Insert column left"],
  ["columnAfter", "Insert column right"],
  ["insertCellsDown", "Insert cells"],
  ["deleteColumn", "Delete column"],
  ["deleteCellsUp", "Delete cells"],
  ["mergeCells", "Merge cells"],
  ["splitCell", "Split cells"],
  ["deleteTable", "Delete table"]
], TABLE_DIALOGS = {
  splitCell: "splitCells",
  deleteCellsUp: "deleteCells",
  insertCellsDown: "insertCells"
}, DIALOG_ALTERNATIVES = {
  deleteCellsUp: ["deleteCellsLeft", "deleteRow", "deleteColumn"],
  insertCellsDown: ["insertCellsRight", "rowBefore", "columnBefore"]
}, WRAP_ITEMS = [
  ["inline", "In Line with Text"],
  ["square", "Square"],
  ["tight", "Tight"],
  ["through", "Through"],
  ["topAndBottom", "Top and Bottom"],
  ["behind", "Behind Text"],
  ["front", "In Front of Text"]
];
function computeMenuItems(state) {
  let groups = [], clip2 = (op, label, disabled) => ({
    id: op,
    label,
    command: { kind: "clipboard", op },
    disabled,
    ...op === "paste" && !state.canReadClipboard && !state.readOnly ? { reason: "menu.pasteUnavailable" } : {}
  });
  groups.push([
    clip2("cut", "menu.cut", state.readOnly || !state.hasSelection),
    clip2("copy", "menu.copy", !state.hasSelection),
    clip2("paste", "menu.paste", state.readOnly || !state.canReadClipboard)
  ]);
  let link = (id, label, command) => ({
    id,
    label,
    command,
    disabled: state.readOnly
  }), insertLink = { kind: "ribbon", action: { type: "link" } };
  if (groups.push(
    state.onLink ? [
      link("link-edit", "menu.editLink", insertLink),
      link("link-remove", "Remove link", { kind: "removeLink" })
    ] : [link("link-insert", "Insert link", insertLink)]
  ), state.onField && groups.push([
    link("field-update", "menu.updateField", {
      kind: "ribbon",
      action: { type: "toc", key: "fields", selection: true }
    }),
    {
      ...link("field-codes", "menu.toggleFieldCodes", { kind: "toggleFieldCodes" }),
      disabled: false
    }
  ]), groups.push([
    link("comment-add", "Add comment", {
      kind: "ribbon",
      action: { type: "comments", key: "add" }
    })
  ]), state.onNote) {
    let { kind, id } = state.onNote;
    groups.push([
      link("note-convert", kind === "footnote" ? "Convert to Endnote" : "Convert to Footnote", {
        kind: "ribbon",
        action: { type: "convertNotes", selection: { kind, id } }
      })
    ]);
  }
  return state.onChart && groups.push([
    link("chart-data", "Edit Data", {
      kind: "ribbon",
      action: { type: "formatDialog", kind: "chartData" }
    }),
    link("chart-format", "Format Chart Area...", {
      kind: "ribbon",
      action: { type: "chart", key: "format" }
    })
  ]), state.pictureWrap && groups.push(
    WRAP_ITEMS.map(([wrap, label], index) => ({
      id: `picture-wrap-${wrap}`,
      label,
      command: { kind: "ribbon", action: { type: "picture", key: "wrap", value: wrap } },
      disabled: state.readOnly || state.vmlFloat === true && wrap === "inline",
      ...state.vmlFloat && wrap === "inline" ? { reason: VML_EDIT_REASON } : {},
      checked: state.pictureWrap === wrap,
      ...index === 0 ? { heading: "Wrap text" } : {}
    })),
    [
      link("picture-format", "Format picture", {
        kind: "ribbon",
        action: { type: "formatPicture" }
      })
    ]
  ), state.inTable && groups.push(
    TABLE_ITEMS.map(([key3, label]) => {
      let dialog = TABLE_DIALOGS[key3], offered = dialog ? [key3, ...DIALOG_ALTERNATIVES[key3] ?? []] : [key3], disabled = state.readOnly || !offered.some((command) => state.canTable(command)), reason = disabled && tableCommandUnavailableReason(key3);
      return {
        id: `table-${key3}`,
        label,
        command: dialog ? { kind: "ribbon", action: { type: "formatDialog", kind: dialog } } : { kind: "ribbon", action: { type: "tableEdit", key: key3 } },
        disabled,
        ...reason ? { reason } : {}
      };
    })
  ), groups.flatMap(
    (group, index) => group.map((item, position) => ({ ...item, separatorBefore: index > 0 && position === 0 }))
  );
}
function selectionInTable2(view) {
  let { $from } = view.state.selection;
  for (let depth = $from.depth; depth > 0; depth--)
    if ($from.node(depth).type === schema.nodes.table) return true;
  return false;
}
function pictureWrapState(view) {
  let pos = selectedPicturePos(view.state), node = pos === void 0 ? null : view.state.doc.nodeAt(pos);
  return node ? { pictureWrap: pictureWrapOf(node), ...node.attrs.vmlFloat ? { vmlFloat: true } : {} } : {};
}
function menuStateFromView(view, readOnly, activeNote) {
  return {
    readOnly: readOnly || !view.editable,
    hasSelection: !view.state.selection.empty,
    onLink: !!linkAtSelection(view),
    inTable: selectionInTable2(view),
    onField: selectedFields(view.state).length > 0,
    onChart: !!selectedChart(view.state)?.editable,
    ...pictureWrapState(view),
    onNote: noteReferenceAtSelection(view) ?? activeNote,
    canReadClipboard: typeof navigator < "u" && (typeof navigator.clipboard?.read == "function" || typeof navigator.clipboard?.readText == "function"),
    canTable: (command) => canExecuteTableCommand(view, command)
  };
}
function withoutMenuItems(items, hidden) {
  return withoutHiddenEntries(items, (item) => hidden.has(item.id));
}
function menuContext(view, readOnly) {
  let { from, to } = view.state.selection, state = menuStateFromView(view, readOnly);
  return {
    selectedText: view.state.doc.textBetween(from, to, `
`),
    from,
    to,
    readOnly: state.readOnly,
    inTable: state.inTable,
    onLink: state.onLink
  };
}
var KEY_ECHO_MS = 500, SCROLL_SETTLE_MS = 300, MENU_SURFACE = ".ProseMirror, .dve-print-pages";
function createContextMenu(host) {
  let menu, disposeDismiss, keyOpenedAt = -1 / 0, close2 = (restoreFocus = true) => {
    menu && (menu.remove(), menu = void 0, disposeDismiss?.(), disposeDismiss = void 0, restoreFocus && host.focusDocument());
  }, execute = async (item, view) => {
    let { command } = item;
    if (command.kind === "ribbon") host.run(command.action);
    else if (command.kind === "removeLink")
      removeLink(view), view.focus();
    else if (command.kind === "toggleFieldCodes")
      toggleFieldCodes(view, false), view.focus();
    else if (command.op === "paste")
      await pasteClipboard(view) || host.warn(translate(host.locale(), "menu.clipboardDenied"));
    else {
      if (host.customization().blockCopy) return;
      await copyOrCut(view, command.op) || host.warn(translate(host.locale(), "menu.clipboardDenied"));
    }
  }, rows = (items, locale) => items.map((item) => ({
    id: item.id,
    label: translate(locale, item.label),
    disabled: item.disabled,
    separatorBefore: item.separatorBefore,
    ...item.heading ? { heading: translate(locale, item.heading) } : {},
    ...item.checked !== void 0 ? { checked: item.checked } : {},
    ...item.disabled && item.reason ? { title: translate(locale, item.reason) } : {}
  })), watchDismissal = () => {
    let dismiss = () => close2(false), openedAt = performance.now(), scrolled = () => {
      performance.now() - openedAt >= SCROLL_SETTLE_MS && dismiss();
    };
    return window.addEventListener("scroll", scrolled, true), host.target.addEventListener("scroll", scrolled), window.addEventListener("resize", dismiss), window.addEventListener("blur", dismiss), () => {
      window.removeEventListener("scroll", scrolled, true), host.target.removeEventListener("scroll", scrolled), window.removeEventListener("resize", dismiss), window.removeEventListener("blur", dismiss);
    };
  }, open2 = (x, y) => {
    let view = host.view();
    if (!view) return;
    close2(false), defineContextMenu();
    let locale = host.locale(), resolved = host.customization(), items = withoutMenuItems(
      computeMenuItems(menuStateFromView(view, host.readOnly(), host.activeNote?.())),
      resolved.menuItems
    ), extra = withHostMenuItems(
      rows(items, locale),
      resolved.menuCommands,
      menuContext(view, host.readOnly())
    ), element = document.createElement("office-ui-context-menu"), state = {
      x,
      y,
      label: translate(locale, "menu.context"),
      items: extra.items
    };
    element.state = state, element.addEventListener("office-menu-request", (event) => {
      let id = event.detail.id;
      if (id.startsWith("host:")) {
        close2(), extra.run(id);
        return;
      }
      let item = items.find((candidate) => candidate.id === id), current2 = host.view();
      !item || !current2 || (close2(), execute(item, current2));
    }), element.addEventListener(
      "office-menu-close",
      (event) => close2(event.detail.reason !== "outside")
    ), menu = element, host.container.append(element), disposeDismiss = watchDismissal(), items.some((item) => item.id === "paste" && !item.disabled) && clipboardReadAllowed().then((allowed) => {
      if (allowed || menu !== element) return;
      let denied = translate(locale, "menu.clipboardDenied");
      element.state = {
        ...state,
        items: state.items.map(
          (row3) => row3.id === "paste" ? { ...row3, disabled: true, title: denied } : row3
        )
      };
    });
  };
  return host.target.addEventListener("contextmenu", (event) => {
    if (!event.target.closest?.(MENU_SURFACE) || (event.preventDefault(), performance.now() - keyOpenedAt < KEY_ECHO_MS)) return;
    let view = host.view();
    view && selectPictureAt(view, event.target);
    let { clientX, clientY } = event;
    setTimeout(() => open2(clientX, clientY), 0);
  }), {
    get isOpen() {
      return !!menu;
    },
    get element() {
      return menu;
    },
    open: open2,
    openAtCaret() {
      let view = host.view();
      if (!view) return;
      keyOpenedAt = performance.now();
      let caret = view.coordsAtPos(view.state.selection.head);
      open2(caret.left, caret.bottom);
    },
    close: close2
  };
}

// src/docx/copy-gate.ts
var DOCX_INTERNAL_DRAG = "application/x-ooxml-docx-drag";
function guardCopyBlockedDrag(event, view) {
  let data = event.dataTransfer;
  if (!data) return;
  data.clearData(), data.items?.clear();
  let carriesFiles = [...data.items ?? []].some((item) => item.kind === "file") || data.types.includes("Files");
  if (!view || view.isDestroyed || !view.editable || !view.dragging || carriesFiles) {
    event.preventDefault(), view && !view.isDestroyed && (view.dragging = null);
    return;
  }
  data.setData(DOCX_INTERNAL_DRAG, "1"), data.effectAllowed = "move";
}
function attachCopyGate(core) {
  let { element } = core, blocked = () => core.viewOptions.customization.blockCopy;
  for (let type of ["copy", "cut"])
    element.addEventListener(
      type,
      (event) => {
        !blocked() || hasOwnClipboard(event) || (event.preventDefault(), event.stopPropagation());
      },
      true
    );
  element.addEventListener("dragstart", (event) => {
    blocked() && !hasOwnClipboard(event) && guardCopyBlockedDrag(event, core.targetView());
  });
}

// src/docx/shortcut-help.ts
function editorShortcutRows(mac, bindings = editorBindings) {
  let rows = /* @__PURE__ */ new Map();
  for (let [binding, label] of Object.entries(EDITOR_BINDING_LABELS)) {
    if (!(binding in bindings)) continue;
    let keys = formatKeys(binding.replaceAll("-", "+"), mac);
    rows.set(label, [...rows.get(label) ?? [], keys]);
  }
  return [...rows].map(([label, keys]) => ({ label, keys: keys.join(" / ") }));
}
function fieldShortcutRows(mac) {
  return Object.entries(FIELD_BINDING_LABELS).map(([binding, label]) => ({
    label,
    keys: formatKeys(binding.replaceAll("-", "+"), mac)
  }));
}
function shortcutRows(registry, mac, disabled = /* @__PURE__ */ new Set()) {
  return [
    ...registry.shortcuts.filter((shortcut) => !disabled.has(shortcut.id)).map((shortcut) => ({
      label: shortcut.label,
      keys: registry.keysFor(shortcut.id, mac).join(" / ")
    })),
    ...editorShortcutRows(mac),
    { label: "Insert link", keys: insertLinkShortcutKeys(mac) },
    ...fieldShortcutRows(mac)
  ].filter((row3) => row3.keys);
}
function createShortcutHelp(onClose) {
  let element = createDialogShell("", "dve-shortcut-help"), note = document.createElement("p");
  note.className = "dve-shortcut-note";
  let table = document.createElement("table"), closeButton = document.createElement("button");
  closeButton.type = "button", closeButton.className = "dve-dialog-primary", element.append(note, table, dialogActions(closeButton));
  let close2 = () => {
    isDialogOpen(element) && (setDialogOpen(element, false), onClose());
  };
  return closeButton.addEventListener("click", close2), onDialogDismiss(element, close2), {
    element,
    get isOpen() {
      return isDialogOpen(element);
    },
    open(rows, locale) {
      element.heading = translate(
        locale,
        "shortcut.dialogTitle"
      ), element.setAttribute("close-label", translate(locale, "Close")), note.textContent = translate(locale, "shortcut.dialogNote"), closeButton.textContent = translate(locale, "shortcut.close"), table.replaceChildren();
      let head = table.createTHead().insertRow();
      for (let key3 of ["shortcut.columnAction", "shortcut.columnKeys"]) {
        let cell = document.createElement("th");
        cell.scope = "col", cell.textContent = translate(locale, key3), head.append(cell);
      }
      let body = table.createTBody();
      for (let row3 of rows) {
        let tr = body.insertRow();
        tr.insertCell().textContent = translate(locale, row3.label);
        let kbd = document.createElement("kbd");
        kbd.textContent = row3.keys, tr.insertCell().append(kbd);
      }
      setDialogOpen(element, true), closeButton.focus();
    },
    close: close2
  };
}

// src/docx/editor-interactions.ts
var REGIONS = ["ribbon", "document", "status"];
function attachEditorInteractions(core, frame) {
  let { element, shell } = core, activeElement = () => element.shadowRoot?.activeElement ?? null, presentation = () => core.pages.views.active === "read" || core.pages.views.active === "focus";
  shell.canvas.tabIndex = -1, attachCanvasClick(core);
  let toDocument = () => {
    let view = core.targetView();
    view?.editable ? focusView(view) : shell.canvas?.focus();
  }, help = createShortcutHelp(toDocument);
  frame.append(help.element);
  let menu = createContextMenu({
    container: frame,
    target: shell.canvas,
    view: () => core.targetView(),
    focusDocument: toDocument,
    readOnly: () => !core.canEditBody(),
    activeNote: () => core.parts.activeNoteStory(),
    locale: () => core.locale,
    run: (action) => routeRibbonAction(core, action),
    warn: (message) => emit(element, "document-warning", message),
    customization: () => core.viewOptions.customization
  });
  shell.contextMenu = menu, attachCopyGate(core);
  let regionElement = (region) => region === "ribbon" ? shell.toolbar : region === "status" ? shell.chrome?.statusBar.element : void 0, currentRegion = () => {
    let active2 = activeElement();
    return REGIONS.find((region) => active2 && regionElement(region)?.contains(active2)) ?? "document";
  }, focusRegion = (region) => {
    if (region === "document") return toDocument();
    let root = regionElement(region);
    if (region === "ribbon" && root) return root.focusTab();
    ([
      ...(root?.shadowRoot ?? root)?.querySelectorAll("button:not([hidden])") ?? []
    ].find((button2) => button2.getClientRects().length > 0) ?? root)?.focus();
  }, layers = [
    { element: void 0, isOpen: () => menu.isOpen, close: () => menu.close(), selfHandled: true },
    { element: help.element, isOpen: () => help.isOpen, close: help.close, selfHandled: true },
    {
      element: core.inserts.linkDialog.element,
      isOpen: () => core.inserts.linkDialog.isOpen,
      close: () => core.inserts.linkDialog.close(),
      selfHandled: true
    },
    {
      element: core.inserts.pictureDialog.element,
      isOpen: () => core.inserts.pictureDialog.isOpen,
      close: () => core.inserts.pictureDialog.close(),
      selfHandled: true
    },
    ...core.formatDialogs.list.map((dialog) => ({
      element: dialog.element,
      isOpen: () => dialog.isOpen,
      close: () => dialog.close(),
      selfHandled: true
    })),
    {
      element: shell.chrome?.backstage.element,
      isOpen: () => !!shell.chrome?.backstage.isOpen,
      close: () => shell.chrome?.closeBackstage(),
      selfHandled: true
    },
    {
      element: shell.searchPanel?.element,
      isOpen: () => !!shell.searchPanel?.isOpen,
      close: () => shell.searchPanel?.close(),
      selfHandled: true
    },
    {
      element: shell.review?.commentsPanel.element,
      isOpen: () => !!shell.review?.commentsOpen,
      close: () => {
        shell.review?.handleComments("toggle"), toDocument();
      },
      selfHandled: false
    }
  ], openLayer = () => layers.find(
    (layer) => layer.isOpen() && (!presentation() || !layer.element || layer.element.getClientRects().length > 0)
  ), escapeOwned = false;
  element.addEventListener(
    "keydown",
    (event) => {
      if (event.key !== "Escape" || event.isComposing) return;
      let path = event.composedPath();
      escapeOwned = layers.some(
        (layer) => layer.selfHandled && layer.isOpen() && (layer.element ? path.includes(layer.element) : path.includes(menu.element))
      ), presentation() && !escapeOwned && !openLayer() && core.pages.views.escape() && (event.preventDefault(), event.stopPropagation());
    },
    true
  );
  let actions = {
    find: () => {
      presentation() || shell.searchPanel?.open("find");
    },
    replace: () => {
      presentation() || shell.searchPanel?.open("replace");
    },
    addComment: () => presentation() || !core.view?.hasFocus() || !shell.review ? false : (routeRibbonAction(core, { type: "comments", key: "add" }), true),
    save: () => {
      shell.chrome?.run("save");
    },
    print: () => {
      shell.chrome?.run("print");
    },
    moveRegion: (direction) => {
      let regions = presentation() ? ["document"] : REGIONS, current2 = currentRegion(), next = (regions.findIndex((region2) => region2 === current2) + direction + regions.length) % regions.length, region = regions[next];
      region && focusRegion(region);
    },
    focusRibbon: () => {
      presentation() || (focusRegion("ribbon"), shell.toolbar?.dispatchEvent(new CustomEvent("dve-keytips")));
    },
    contextMenu: () => {
      currentRegion() === "document" && menu.openAtCaret();
    },
    help: () => {
      menu.close(false), help.open(
        shortcutRows(registry, mac(), core.viewOptions.customization.shortcuts),
        core.locale
      );
    },
    escape: () => {
      if (escapeOwned) return false;
      let open2 = openLayer();
      if (open2) open2.close();
      else if (currentRegion() === "document") return false;
      return toDocument(), true;
    }
  }, mac = () => isMacPlatform(), registry = createShortcutRegistry(actions);
  installKeyboard(element, registry, () => ({
    readOnly: !core.canEditBody(),
    mac: mac(),
    disabled: core.viewOptions.customization.shortcuts
  }));
}

// src/docx/chart-format-pane-slot.ts
function chartFormatPaneSlot(host) {
  let slot2 = document.createElement("div");
  slot2.className = "dve-chart-format-pane", slot2.hidden = true;
  let pane, loading3, load = () => loading3 ??= import('./chart-format-pane-DEIY6AKY.js').then(({ createChartFormatPane }) => (pane = createChartFormatPane(host), slot2.replaceWith(pane.element), pane));
  return {
    get element() {
      return pane?.element ?? slot2;
    },
    get isOpen() {
      return pane?.isOpen ?? false;
    },
    open(target) {
      load().then((loaded3) => loaded3.open(target));
    },
    close() {
      pane?.close();
    },
    refresh() {
      pane?.refresh();
    }
  };
}

// src/docx/editor-shell.ts
function createChrome(core, api) {
  let { element, shell } = core, host = () => element;
  return new EditorChrome({
    element,
    model: () => core.model,
    fileGeneration: () => core.fileGeneration,
    saveCopyOnly: () => !!core.recovery?.requiresCopy || !!core.loaded?.requiresConversionCopy || core.requiresMacroCopy || core.requiresSignatureCopy,
    wordExtension: () => core.wordExtension,
    binaryCopyAvailable: () => core.loaded?.binarySource === "doc" && (!core.vba.hasProjectChanges || !!(core.loaded.saveBinaryWithVba && core.vba.binaryProjectEdit("word"))),
    ribbon: () => shell.toolbar,
    manageAddIns: () => core.inserts.handle({ type: "officeAddIns", mode: "myAddIns" }),
    wordCount: () => {
      let doc = core.view?.state.doc;
      return doc ? documentWordCount(doc, element.lang || void 0) : 0;
    },
    showWordCount: (anchor) => {
      let view = core.targetView();
      view && showWordCount(anchor, view, core.locale, element.lang || void 0, element.shadowRoot);
    },
    locale: () => core.locale,
    readOnly: () => core.readOnly,
    setReadOnly: (readOnly) => {
      core.reportReadOnly(() => api.setReadOnly(readOnly));
    },
    newDocument: () => api.setDocumentModel(null),
    load: (bytes, name, cloud) => api.load(bytes, name, cloud),
    ...core.recovery ? { recovery: core.recovery } : {},
    save: (kind) => api.saveBytes(kind),
    exportPdf: (options) => api.exportPdf(options),
    pdfContext: () => editorPdfContext(core),
    storage: () => core.cloudFile?.storage ?? core.storage,
    fileProviders: () => core.fileProviders,
    saveStateChanged: (state) => {
      state !== "saving" && core.dirtyState.set(state === "dirty");
    },
    print: () => {
      core.mailings?.stopPreview(), core.updateFieldsBeforePrint().then(() => core.pages.print());
    },
    history: (key3) => {
      core.view && (core.parts.usesBodyHistory() ? core.parts.runHistory(key3) : runRibbonCommand(core.view, { type: "history", key: key3 }, core.collab.ids), typeof document.execCommand == "function" && core.targetView()?.focus());
    },
    toggleComments: () => shell.review?.handleComments("toggle"),
    collaborating: () => core.collab.active,
    share: () => {
      let editor = element;
      return {
        state: () => editor.collaborationState,
        start: (options) => {
          element[SHARED] = options, editor.collaboration = options;
        },
        stop: () => editor.stopCollaboration()
      };
    },
    userName: () => core.reviewAuthor,
    setViewMode: (mode) => core.pages.setViewMode(mode),
    setZoom: (percent2) => core.pages.setZoom(percent2),
    options: () => ({
      locale: core.locale,
      theme: core.theme,
      author: core.reviewAuthor,
      ...core.viewOptions.proofing,
      showRuler: !!shell.canvas?.querySelector(".dve-ruler"),
      showMarks: shell.paper?.hasAttribute("data-show-marks") ?? false,
      showBookmarks: core.inserts.bookmarksShown,
      showThumbnails: core.viewOptions.showThumbnails,
      updateFieldsBeforePrint: core.viewOptions.updateFieldsBeforePrint,
      ...fontDownloadOptions(core.webfonts)
    }),
    setOption: (key3, value) => {
      key3 === "allowFontDownloads" ? setFontDownloads(core, value === "true") : isWordProofingKey(key3) ? (core.viewOptions.proofing[key3] = value === "true", key3 === "spellCheck" && core.view?.setProps({
        attributes: { spellcheck: value }
      })) : key3 === "showBookmarks" ? core.inserts.setShowBookmarks(value === "true") : key3 === "updateFieldsBeforePrint" ? core.viewOptions.updateFieldsBeforePrint = value === "true" : key3 === "showThumbnails" ? element.toggleAttribute("show-thumbnails", value === "true") : key3 === "showRuler" || key3 === "showMarks" ? (key3 === "showRuler" ? !!shell.canvas?.querySelector(".dve-ruler") : shell.paper?.hasAttribute("data-show-marks") ?? false) !== (value === "true") && core.inserts.handle({ type: key3 === "showRuler" ? "ruler" : "showMarks" }) : element.setAttribute(key3 === "author" ? "review-author" : key3, value);
    },
    hiddenActions: () => host().hiddenActions,
    setHiddenActions: (ids) => {
      host().hiddenActions = ids, emit(element, "ribbon-customize", host().hiddenActions);
    },
    customization: () => core.viewOptions.customization,
    regionContext: (region) => wordRegionContext(core, region),
    reportError: (error) => dispatchDocumentError(element, error),
    inspectDocument: () => core.formatDialogs.open("inspectDocument")
  });
}
function buildShell(core, api) {
  let { element, shell } = core;
  if (shell.paper) {
    attachPrintEditing(core), attachSurface(core);
    return;
  }
  element.classList.add("dve-host");
  let root = element.attachShadow({ mode: "open" }), style = document.createElement("style");
  style.textContent = editorStyleText;
  let frame = document.createElement("section");
  frame.className = "dve-frame";
  let toolbar = core.surfaceOnly ? void 0 : createRibbon(core.locale);
  toolbar && on(
    toolbar,
    "ribbon-action",
    (event) => routeRibbonAction(
      core,
      event.detail,
      event.target instanceof HTMLElement ? event.target : void 0
    )
  ), frame.addEventListener("docx-document-theme", (event) => {
    event instanceof CustomEvent && event.detail && (event.detail.theme = core.model.theme);
  }), toolbar && attachRibbonHistoryKeys(
    toolbar,
    (key3) => routeRibbonAction(core, { type: "history", key: key3 }, void 0)
  ), toolbar?.addEventListener("office-ribbon-select", (event) => {
    event instanceof CustomEvent && event.detail?.tab === "table-layout" && syncTableTab(core, true), event instanceof CustomEvent && event.detail?.tab === "draw" && loadDrawTab(core);
  });
  let canvas = document.createElement("main");
  canvas.className = "dve-canvas";
  let paper = document.createElement("div");
  paper.className = "dve-paper", canvas.append(paper);
  let printLayout = createPrintLayoutController(
    canvas,
    (blockId, offset) => {
      core.pages.setViewMode("draft"), core.view && moveCursorToBlock(core.view, blockId, offset);
    },
    (partName, contentType) => core.imageMedia.urlFor(partName, contentType),
    () => core.refreshControls(),
    () => core.reviewDisplayMode,
    () => core.pages.viewMode === "print",
    () => {
      let fieldCodes = fieldCodeDisplay(core.view?.state);
      return { pageReferenceLanguage: core.locale, ...fieldCodes && { fieldCodes } };
    }
  );
  canvas.append(printLayout.element);
  let scrollFrame;
  if (canvas.addEventListener(
    "scroll",
    () => {
      core.pages.viewMode !== "print" || scrollFrame !== void 0 || (scrollFrame = requestAnimationFrame(() => {
        scrollFrame = void 0, !(!element.isConnected || core.pages.viewMode !== "print") && core.refreshPageStatus();
      }));
    },
    { passive: true }
  ), shell.printLayout = printLayout, core.surfaceOnly) {
    frame.append(canvas), root.append(style, frame), Object.assign(shell, { canvas, paper }), attachPrintEditing(core), attachCanvasClick(core), attachSurface(core), attachCopyGate(core), applyShellLabels(element, paper, core.locale);
    return;
  }
  if (!toolbar) return;
  shell.navigator = new PageNavigator({
    pages: () => printLayout.pageElements(),
    pageSnapshot: (index) => printLayout.pageSnapshot(index),
    version: () => printLayout.layoutVersion(),
    goTo: (page) => {
      printLayout.scrollToPage(page), core.refreshControls();
    },
    close: () => element.toggleAttribute("show-thumbnails", false)
  }), shell.searchPanel = createSearchPanel({
    getView: () => core.view,
    stories: editorSearchStories(core),
    // A story Find opened keeps the caret, as closing Word's Find dialog leaves you in it.
    onClose: () => core.targetView()?.focus()
  }), closeStoryWhenFindBlurs(core, shell.searchPanel.element), shell.headings = new HeadingNavigator({
    model: () => core.model,
    view: () => core.view,
    stories: editorSearchStories(core),
    goTo: (id) => {
      core.pages.setViewMode("draft"), core.view && moveCursorToBlock(core.view, id, 0), core.view?.dispatch(core.view.state.tr.scrollIntoView());
    },
    close: () => {
      shell.headings?.setOpen(false), core.refreshControls(), core.view?.focus();
    }
  }), shell.searchPanel.setLocale(core.locale);
  let review = new ReviewController({
    getModel: () => core.model,
    setModel: (model) => {
      core.model = model;
    },
    getView: () => core.view,
    getReviewAuthor: () => core.reviewAuthor,
    getReviewMarkup: () => core.reviewMarkup,
    getCollaborationIds: () => core.collab.ids,
    getYjs: () => core.collab.yjs,
    canEditComments: () => core.canEditBody() && (!core.collab.active || !!core.collab.yjs?.sharedComments),
    getCommentPolicy: () => core.viewOptions.customization.comments,
    getRevisionPolicy: () => core.viewOptions.customization.revisions,
    notifyChange: () => core.notifyChange(),
    refresh: () => core.refreshControls()
  });
  shell.review = review, review.setLocale(core.locale), core.inserts.setLocale(core.locale), core.formatDialogs.setLocale(core.locale);
  let body = document.createElement("div");
  body.className = "dve-body", body.dataset.officeAddInDock = "", shell.chartFormat = chartFormatPaneSlot({
    view: () => core.targetView(),
    theme: () => core.model.theme,
    locale: () => core.locale,
    canEdit: () => core.canEditBody()
  }), body.append(
    shell.navigator.element,
    shell.headings.element,
    canvas,
    core.inserts.smartArt.pane,
    review.commentsPanel.element,
    shell.chartFormat.element,
    core.formatDialogs.restrictEditingPane
  );
  let vbaNotices = document.createElement("div");
  shell.vbaNotices = vbaNotices, frame.append(toolbar, vbaNotices, shell.searchPanel.element, body);
  let chrome = createChrome(core, api);
  shell.chrome = chrome, chrome.mount(frame, toolbar), frame.append(
    core.inserts.linkDialog.element,
    core.inserts.pictureDialog.element,
    core.inserts.smartArt.dialog.element,
    ...core.formatDialogs.elements.filter((el) => el !== core.formatDialogs.restrictEditingPane),
    core.inserts.pictureInput,
    core.inserts.changeInput,
    core.inserts.compressDialog.element,
    core.inserts.bulletInput
  ), core.pendingFileName && (chrome.fileName = core.pendingFileName), root.append(style, frame), Object.assign(shell, { toolbar, canvas, paper }), attachSurface(core), attachPrintEditing(core), applyRibbonAddIns(core), chrome.setLocale(core.locale), applyViewOptions(core), chrome.applyCustomization(), attachEditorInteractions(core, frame), element.setAttribute("role", "region"), applyShellLabels(element, paper, core.locale);
}
function applyRibbonAddIns(core) {
  let toolbar = core.shell.toolbar;
  if (!toolbar) return;
  let before = toolbar.querySelector("[data-add-in]");
  syncRibbonAddIns(toolbar, core.ribbonAddIns, { panelClass: "ribbon-panel" }), toolbar.querySelector("[data-add-in]") !== before && refitRibbon(toolbar);
}
function attachSurface(core) {
  core.shell.surfaceNavigation ??= attachSurfaceNavigation(core);
}
function attachPrintEditing(core) {
  let { shell } = core;
  if (shell.printLayout?.connect(), shell.printEditing || !shell.printLayout || !shell.paper) return;
  shell.printFloats = attachPrintFloatSelection({
    pages: shell.printLayout.element,
    paper: shell.paper,
    view: () => core.view,
    printActive: () => core.pages.viewMode === "print"
  }), shell.printEditing = createPrintEditingBridge(
    shell.printLayout.element,
    shell.paper,
    () => core.view,
    shell.printLayout.resolveClick,
    shell.canvas,
    (id, offset) => shell.printLayout?.ensureBlock(id, offset),
    shadedRanges(core)
  ), shell.printEditing.setActive(core.pages.viewMode === "print");
  let { printLayout } = shell;
  shell.printStoryEditing = attachPrintStoryEditing({
    pages: printLayout.element,
    parts: core.parts,
    model: () => core.model,
    printActive: () => core.pages.viewMode === "print",
    holdLayout: (held, page) => printLayout.holdLayout(held, page),
    locale: () => core.locale
  }), shell.printNoteEditing = attachPrintNoteEditing({
    pages: printLayout.element,
    parts: core.parts,
    model: () => core.model,
    view: () => core.view,
    printActive: () => core.pages.viewMode === "print",
    holdLayout: (held, page) => printLayout.holdLayout(held, page),
    showBlock: (id, offset) => printLayout.ensureBlock(id, offset)
  });
}
function shadedRanges(core) {
  let editable2 = editableControlShading(core), fields = fieldShading(core), decorations2 = decorationShading(core);
  return () => [...editable2(), ...fields(), ...decorations2()];
}
function revealTarget(core, target) {
  let view = core.view;
  if (!view || view.isDestroyed) return false;
  let range = revealRange(view.state.doc, target);
  if (!range) return false;
  if (core.pages.viewMode === "print" && core.shell.printEditing?.reveal(range.from, range.to))
    return true;
  let { node } = view.domAtPos(range.from + 1);
  return (node instanceof Element ? node : node.parentElement)?.scrollIntoView?.({ block: "center" }), true;
}

// src/docx/building-blocks-actions.ts
function hyperlinkRequest(core) {
  let view = core.targetView();
  if (!view) return;
  let { from, to } = view.state.selection;
  return {
    href: linkAtSelection(view)?.href ?? null,
    text: view.state.doc.textBetween(from, to, " "),
    apply: (href, text) => core.canEditBody() && applyLink(view, { href }, text),
    remove: () => core.canEditBody() && removeLink(view)
  };
}
function findReplaceRequest(core) {
  let editing = new SearchController(() => core.targetView()), stories = new SearchController(() => core.view, editorSearchStories(core)), controller = editing;
  return {
    get status() {
      return controller.status;
    },
    get canReplace() {
      return core.canEditBody();
    },
    search: (query, options, scope) => (controller = scope ? stories : editing, scope && scope !== stories.status.scope && stories.setScope(scope), controller.search(query, options)),
    scopes: () => stories.scopes(),
    findNext: () => controller.findNext() !== null,
    findPrevious: () => controller.findPrevious() !== null,
    replaceOne: (replacement) => core.canEditBody() && controller.replaceOne(replacement),
    replaceAll: (replacement) => core.canEditBody() ? controller.replaceAll(replacement) : 0
  };
}
function wordHostActionProps(core) {
  let ready = () => !!core.targetView() && !core.loading, editable2 = () => ready() && core.canEditBody() && !!core.targetView()?.editable, linkEnabled = () => editable2() && !!core.surfaceActions.onOpenHyperlinkDialog, findEnabled = () => ready() && !!core.surfaceActions.onOpenFindReplace, pictureEnabled = () => editable2() && !!core.surfaceActions.onOpenImagePicker, supplied = core.surfaceActions;
  return {
    /** Which workflows the host supplied a callback for, whether or not they are usable now. */
    hostWorkflows: {
      hyperlink: !!supplied.onOpenHyperlinkDialog,
      findReplace: !!supplied.onOpenFindReplace,
      picture: !!supplied.onOpenImagePicker
    },
    canInsertLink: linkEnabled(),
    canFindReplace: findEnabled(),
    canInsertPicture: pictureEnabled(),
    /** Opens the host's link dialog for the selection. Returns false when not enabled. */
    openHyperlinkDialog: () => {
      let open2 = core.surfaceActions.onOpenHyperlinkDialog, request = linkEnabled() && open2 ? hyperlinkRequest(core) : void 0;
      return !request || !open2 ? false : (open2(request), true);
    },
    /** Opens the host's find and replace workflow. Returns false when not enabled. */
    openFindReplace: () => {
      let open2 = core.surfaceActions.onOpenFindReplace;
      return !findEnabled() || !open2 ? false : (open2(findReplaceRequest(core)), true);
    },
    /** Opens the host's picture picker. Returns false when not enabled. */
    openImagePicker: () => {
      let open2 = core.surfaceActions.onOpenImagePicker;
      return !pictureEnabled() || !open2 ? false : (open2({
        insert: (file) => editable2() ? core.inserts.insertPictureFile(file) : Promise.resolve(false)
      }), true);
    }
  };
}

// src/docx/building-blocks-read-aloud.ts
function wordReadAloudProps(core) {
  let session = core.readAloud;
  return {
    /** A document is on screen and the browser can speak. */
    canReadAloud: session.available,
    /** This editor is reading now. Another editor reading leaves it false. */
    readingAloud: session.playing,
    /**
     * Why Read Aloud is not or no longer playing: `unsupported` (no speech synthesis),
     * `empty` (nothing to read) or `error` (the voice failed). Null otherwise. The host words it.
     */
    readAloudIssue: session.issue,
    /** Starts reading, taking the voice over from another editor. Says why nothing started. */
    onReadAloud: () => core.readAloud.start(),
    /** Stops this editor's playback. Returns whether it was playing. */
    onStopReadAloud: () => core.readAloud.stop()
  };
}

// src/docx/building-blocks.ts
var ALIGNMENTS3 = {
  left: "left",
  start: "left",
  center: "center",
  right: "right",
  end: "right",
  justify: "justify",
  both: "justify"
}, TOOLBAR_LABELS = [
  "Bold",
  "Italic",
  "Underline",
  "Undo",
  "Redo",
  "Font",
  "Font size",
  "Align left",
  "Align center",
  "Align right",
  "Justify",
  "Bulleted list",
  "Numbered list",
  "Insert link",
  "Find",
  "Insert picture",
  "Read aloud"
];
function listState(kind) {
  return kind === "decimal" ? "number" : kind;
}
function storyEditable(core) {
  return !!(core.targetView()?.editable && core.canEditBody() && !core.loading);
}
function wordHistoryState(core) {
  let state = core.targetView()?.state;
  if (!state || !storyEditable(core)) return { canUndo: false, canRedo: false };
  let shared2 = wordYjsPluginKey.getState(state);
  return {
    canUndo: !!(shared2 ? wordYjsUndo : undo)(state),
    canRedo: !!(shared2 ? wordYjsRedo : redo)(state)
  };
}
function runWordAction(core, action) {
  return core.loading || !core.canEditBody() || !core.targetView()?.editable ? false : (routeRibbonAction(core, action), core.refreshControls(), true);
}
function wordToolbarProps(core) {
  let state = core.targetView()?.state, canEdit = storyEditable(core), values = /* @__PURE__ */ new Map(), add = (key3, value2) => {
    values.has(key3) || values.set(key3, /* @__PURE__ */ new Set()), values.get(key3).add(value2);
  };
  if (state) {
    let sample = (text, paragraph2, pos) => {
      for (let key3 of ["bold", "italic", "underline"])
        add(
          key3,
          text.marks.some((mark2) => mark2.type.name === key3)
        );
      let font = effectiveFont(state, text, paragraph2, pos);
      add("fontFamily", font.family), add("fontSize", font.size), add("alignment", ALIGNMENTS3[String(paragraph2.attrs.align ?? "left")] ?? "left");
    };
    state.selection.empty ? sample(
      schema.text("x", state.storedMarks ?? state.selection.$from.marks()),
      state.selection.$from.parent,
      state.selection.$from.pos
    ) : state.doc.nodesBetween(state.selection.from, state.selection.to, (node, pos, parent) => {
      node.isText && parent && sample(node, parent, pos);
    });
  }
  let value = (key3, fallback) => {
    let set = values.get(key3);
    return set?.size ? set.size === 1 ? [...set][0] : null : fallback;
  }, run = (action) => runWordAction(core, action), history4 = wordHistoryState(core);
  return {
    labels: Object.fromEntries(
      TOOLBAR_LABELS.map((label) => [label, translate(core.locale, label)])
    ),
    canEdit,
    list: listState(
      state ? listKindOf(state.selection.$from.parent, core.model.numberingCatalog) : null
    ),
    selection: state ? { from: state.selection.from, to: state.selection.to } : null,
    bold: value("bold", false),
    italic: value("italic", false),
    underline: value("underline", false),
    fontFamily: value("fontFamily", "Calibri"),
    fontSize: value("fontSize", 11),
    alignment: value("alignment", "left"),
    canUndo: history4.canUndo,
    canRedo: history4.canRedo,
    onBold: () => run({ type: "format", key: "bold" }),
    onItalic: () => run({ type: "format", key: "italic" }),
    onUnderline: () => run({ type: "format", key: "underline" }),
    onFontFamilyChange: (family) => run({ type: "font", key: "family", value: family }),
    onFontSizeChange: (size) => run({ type: "font", key: "size", value: String(size) }),
    onAlignmentChange: (alignment) => run({ type: "align", value: alignment }),
    onListChange: (kind) => run({ type: "list", key: kind }),
    onUndo: () => run({ type: "history", key: "undo" }),
    onRedo: () => run({ type: "history", key: "redo" }),
    ...wordHostActionProps(core),
    ...wordReadAloudProps(core)
  };
}
var ZOOM_STEP = 10, clamp2 = (value, low, high) => Math.min(Math.max(value, low), high);
function wordPageStatus(core) {
  return core.pages.viewMode === "print" ? core.shell.printLayout?.pageStatus() ?? null : null;
}
function goToWordPage(core, target) {
  let now = wordPageStatus(core);
  return !now || !Number.isFinite(target) ? false : (core.shell.printLayout?.scrollToPage(clamp2(Math.round(target), 1, now.total)), core.refreshControls(), true);
}
function wordZoom(core) {
  return Math.round(core.pages.zoom * 100);
}
function setWordZoom(core, percent2) {
  return Number.isFinite(percent2) ? (core.pages.setZoom(clamp2(Math.round(percent2), ZOOM_MIN, ZOOM_MAX)), core.refreshControls(), true) : false;
}
function stepWordZoom(core, direction) {
  return setWordZoom(core, wordZoom(core) + direction * ZOOM_STEP);
}
function wordNavigationProps(core) {
  let status = wordPageStatus(core), page = status?.current ?? 1, pageCount = status?.total ?? 1, live = () => wordPageStatus(core), goTo = (target) => goToWordPage(core, target);
  return {
    labels: {
      "Previous page": translate(core.locale, "Previous page"),
      "Next page": translate(core.locale, "Next page"),
      "Layout view": translate(core.locale, "Layout view"),
      ...Object.fromEntries(DOCUMENT_VIEWS.map(([, key3]) => [key3, translate(core.locale, key3)]))
    },
    viewMode: core.pages.views.active,
    /** False in Draft, where there are no pages to move between. */
    pagesAvailable: status !== null,
    page,
    pageCount,
    pageText: formatPageStatus(core.locale, page, pageCount),
    canGoPrevious: status !== null && page > 1,
    canGoNext: status !== null && page < pageCount,
    onGoToPage: goTo,
    onPreviousPage: () => {
      let now = live();
      return !!(now && now.current > 1) && goTo((now?.current ?? 1) - 1);
    },
    onNextPage: () => {
      let now = live();
      return !!(now && now.current < now.total) && goTo((now?.current ?? 1) + 1);
    },
    onViewModeChange: (mode) => isDocumentView(mode) ? (core.pages.setViewMode(mode), true) : false
  };
}
function wordStatusProps(core) {
  let doc = core.view?.state.doc, words = doc ? documentWordCount(doc, core.element.lang || void 0) : 0, zoom = wordZoom(core), setZoom = (percent2) => setWordZoom(core, percent2);
  return {
    labels: { Zoom: translate(core.locale, "Zoom") },
    words,
    wordText: formatWordCount(core.locale, words),
    zoom,
    minZoom: ZOOM_MIN,
    maxZoom: ZOOM_MAX,
    onZoomChange: setZoom,
    onZoomIn: () => stepWordZoom(core, 1),
    onZoomOut: () => stepWordZoom(core, -1)
  };
}

// src/docx/element-api.ts
var HTMLElementBase = typeof HTMLElement > "u" ? class {
} : HTMLElement, DocxEditorApi = class extends HTMLElementBase {
  /** Package limits for subsequent DOCX loads. Omitted fields use the core defaults. */
  limits = void 0;
  /** Optional recipient provider, called only when selected from Mailings. */
  get mailMergeDataSource() {
    return this.core.mailMergeDataSource;
  }
  set mailMergeDataSource(source) {
    this.core.mailMergeDataSource = source;
  }
  /** Delivers a confirmed email merge. Set false to disable both delivery and local drafts. */
  get emailProvider() {
    return this.core.emailProvider;
  }
  set emailProvider(provider) {
    this.core.emailProvider = provider;
  }
  /** Choose before connecting. This mode mounts only the document and its editing surface. */
  get surfaceOnly() {
    return this.core.surfaceOnly;
  }
  set surfaceOnly(value) {
    if (this.core.shell.paper && value !== this.core.surfaceOnly)
      throw new Error("Choose surfaceOnly before mounting the editor.");
    this.core.surfaceOnly = !!value;
  }
  getToolbarProps() {
    return wordToolbarProps(this.core);
  }
  /** Page, view mode and navigation callbacks for custom page controls. */
  getNavigationProps() {
    return wordNavigationProps(this.core);
  }
  /** Word count and zoom for custom status controls. */
  getStatusProps() {
    return wordStatusProps(this.core);
  }
  /**
   * Host-owned dialogs for surface mode: `onOpenHyperlinkDialog`, `onOpenFindReplace` and
   * `onOpenImagePicker`. A workflow without its callback is reported as not enabled.
   */
  get surfaceActions() {
    return this.core.surfaceActions;
  }
  set surfaceActions(value) {
    this.core.surfaceActions = { ...value }, this.core.view && this.core.refreshControls();
  }
  /**
   * Host-owned storage. When set, File > Save and Save As hand the saved bytes to
   * `storage.save()` instead of downloading them, and File > Open asks `storage.open()` (when it
   * has one) instead of showing the file picker. The cancelable `file-command` event still fires
   * first; a host that prevents it handles the command itself.
   */
  get storage() {
    return this.core.storage;
  }
  set storage(value) {
    this.core.storage = value ?? void 0;
  }
  /**
   * Cloud places for File > Open (OneDrive and the like). When non-empty, Open lists "This
   * device" and one place per provider. A file opened from a place loads like any other, locks
   * the editor when the provider says it cannot be edited, and saves through the file's own
   * storage (not `storage`) until another document loads. Opening from a place does not fire
   * `file-command`: the host chose the providers.
   */
  get fileProviders() {
    return this.core.fileProviders;
  }
  set fileProviders(value) {
    let next = value ?? [], current2 = this.core.fileProviders;
    next.length === current2.length && next.every((p, i) => p === current2[i]) || (this.core.fileProviders = [...next], this.core.shell.chrome?.backstage.relocalize());
  }
  /**
   * Webfonts for the document fonts the reader has neither installed nor embedded. Unset (the
   * default): the reader decides in File > Options > Trust Center (off until turned on; when on,
   * Google Fonts). `false`: off, nothing is requested. A set value locks that toggle, which then
   * shows it read-only. `{ baseUrl }`: such a family that the Google
   * Fonts catalogue serves, or its metric-compatible clone (Calibri as Carlito), is requested from
   * that CSS2 endpoint (`https://fonts.googleapis.com/css2`, or a self-hosted mirror) with only
   * the family names, and `load` waits briefly (150 ms) for the faces before showing the document. An
   * invalid `baseUrl` warns and stays off. Read when a document loads; changing it re-requests
   * for the document on screen.
   */
  get googleFonts() {
    return this.core.webfonts.option;
  }
  set googleFonts(value) {
    this.core.webfonts.option = value, this.core.view && refreshDocxWebfonts(this.core);
  }
  /**
   * Font files the host supplies, as `exportDocxPdf` takes them (`{ family, data, bold?, italic? }`
   * with TrueType, OpenType or WOFF bytes), ready `FontFace` objects, or `{ family, src }` URLs
   * the host serves. They are added to the page's fonts before a document loaded with `load` is
   * first laid out, every view measures and draws with them, and the PDF export embeds the
   * TrueType ones, so the editor and the export break lines the same way. Changing the list
   * removes the faces it no longer names and lays the document out again once the new ones have
   * loaded; a new array with the same entries changes nothing. Faces this editor added are
   * removed when it leaves the page. Nothing is fetched except a URL the host names.
   */
  get fonts() {
    return this.core.fontsOption;
  }
  set fonts(value) {
    this.core.fontsOption = value ?? void 0, this.core.hostFonts.set(value);
  }
  get loading() {
    return this.core.loading;
  }
  /** Selection and formatting updates, including changes which do not dirty the document. */
  subscribeEditorState(listener) {
    return this.addEventListener("editor-state-change", listener), () => this.removeEventListener("editor-state-change", listener);
  }
  /** Join a synchronized Yjs room after loading its matching source package. */
  startYjsCollaboration(session, options) {
    joinYjs(this.core, session, options);
  }
  /** Who is in the room, and whether it is synced; the off state when not sharing. */
  get collaborationState() {
    return this.core.room.state();
  }
  reconnectCollaboration() {
    let { core } = this, session = core.collab.yjs?.session ?? core.room.pendingSession;
    if (!session) throw new Error("No Yjs collaboration session.");
    session.reconnect();
  }
  resyncCollaboration() {
    return this.core.collab.yjs?.resync() ?? false;
  }
  publishPresence(profile) {
    if (this.core.collab.yjs) {
      let validated = yjsPresenceProfile(profile);
      return this.reviewAuthor = validated.name, this.core.collab.yjs.session.awareness.setLocalStateField("user", validated), null;
    }
    if (!this.core.collab.presence)
      throw new Error("Start collaboration before publishing presence.");
    return this.reviewAuthor = profile.name || this.reviewAuthor, this.core.collab.presence.publish(profile);
  }
  receivePresence(message) {
    if (!this.core.collab.presence)
      throw new Error("Start collaboration before receiving presence.");
    return this.core.collab.presence.receive(message);
  }
  leavePresence() {
    return this.core.collab.yjs?.session.awareness.setLocalStateField("cursor", null), this.core.collab.presence?.leave() ?? null;
  }
  /**
   * Makes each body field one unit, as a field whose result must not change: a click in it selects
   * the whole field, typing never edits its result, and Backspace or Delete removes it whole (the
   * first press beside it selects it). Default false. `field-select` reports the field either way.
   */
  get atomicFields() {
    return this.core.atomicFields;
  }
  set atomicFields(value) {
    this.core.atomicFields = !!value;
  }
  /**
   * Lets character formatting be added or removed inside a `contentLocked` or `sdtContentLocked`
   * content control, on its text and on the fields, note references and pictures it holds: bold,
   * italic, underline, colour, highlight, font, size, character style and the other Font dialog
   * effects (small caps, double strikethrough), except hidden text, which stays refused so a locked
   * value cannot be made to disappear. Typing, deleting, splitting a paragraph and paragraph
   * properties stay refused. An opt-in departure from the lock, which otherwise refuses every change
   * to what the control holds. Default false.
   */
  get contentLockAllowsFormatting() {
    return this.core.contentLockAllowsFormatting;
  }
  set contentLockAllowsFormatting(value) {
    this.core.contentLockAllowsFormatting = !!value;
  }
  /**
   * Shades, in Print Layout, the text of every body content control the reader can type in: no
   * lock or `sdtLocked`, and not inside a `contentLocked` or `sdtContentLocked` control. Not shown
   * when the editor is read-only or Restrict Editing allows only reading or comments. The colour
   * is `--dve-editable-control`. Default false.
   */
  get highlightEditableControls() {
    return this.core.highlightEditableControls;
  }
  set highlightEditableControls(value) {
    this.core.highlightEditableControls = !!value, this.core.shell.printEditing?.refresh();
  }
  /**
   * Word's Field shading option, for display only: in Print Layout, shades each body field from
   * its start to its end (a nested field with the field holding it), `'always'` or only for the
   * fields the selection touches (`'selected'`). Never printed, exported or saved. The colour is
   * `--dve-field-shading`. Default `'never'`.
   */
  get fieldShading() {
    return this.core.fieldShading;
  }
  set fieldShading(value) {
    this.core.fieldShading = value === "always" || value === "selected" ? value : "never", this.core.shell.printEditing?.refresh();
  }
  /**
   * Classes for a host's targets, for display only: in Print Layout, the text of each target (as
   * `reveal()` names it: a field, a content control, a paragraph) is covered by one box per line,
   * or with `box: 'block'` by one box over all its lines, edge to edge of the text area. The boxes
   * carry the class `className`, also exposed as a CSS part, so the page can style them with
   * `docx-editor::part(<className>)`. Follows the edits; a target the document no longer holds is
   * skipped. Never printed, exported or saved. Default none.
   */
  get decorations() {
    return this.core.decorations;
  }
  set decorations(value) {
    this.core.decorations = Array.isArray(value) ? [...value] : [], this.core.shell.printEditing?.refresh();
  }
  /** Shows the left rail of page thumbnails. Needs Print Layout; reflected to `show-thumbnails`. */
  get showThumbnails() {
    return this.core.viewOptions.showThumbnails;
  }
  set showThumbnails(value) {
    let next = !!value;
    next !== this.core.viewOptions.showThumbnails && (this.core.viewOptions.showThumbnails = next, applyViewOptions(this.core)), reflectAttribute(this, "show-thumbnails", this.showThumbnails);
  }
  /**
   * Read Aloud options. `stopOnEdit` (default false) also stops playback when the document is
   * edited; replacing or reloading the document and unmounting always stop it.
   */
  get readAloud() {
    return this.core.viewOptions.readAloud;
  }
  set readAloud(value) {
    this.core.viewOptions.readAloud = value ? { ...value } : null;
  }
  /**
   * Tabs a host adds after Word's own, as an Office add-in does. Each command runs its `run`
   * callback and dispatches `office-ribbon-add-in` (`{ tab, command }`) from the editor.
   */
  get ribbonAddIns() {
    return this.core.ribbonAddIns;
  }
  set ribbonAddIns(value) {
    this.core.ribbonAddIns = value ?? [], applyRibbonAddIns(this.core);
  }
  /** Hides the ribbon (the title bar and status bar stay). Default true; `show-toolbar="false"`. */
  get showToolbar() {
    return this.core.viewOptions.showToolbar;
  }
  set showToolbar(value) {
    let next = !!value;
    next !== this.core.viewOptions.showToolbar && (this.core.viewOptions.showToolbar = next, applyViewOptions(this.core)), reflectAttribute(this, "show-toolbar", this.showToolbar);
  }
  /**
   * Ribbon controls to hide, by stable id (`RIBBON_ACTION_IDS`, e.g. `'bold'`). Unknown ids are
   * ignored. The old English labels (`'Bold'`) are still accepted for one release: they are mapped
   * to ids and reported through a `document-warning` event. Reading returns ids only.
   */
  get hiddenActions() {
    return this.core.viewOptions.hiddenActions;
  }
  set hiddenActions(value) {
    let { ids: next, legacy } = normalizeRibbonActions(Array.isArray(value) ? value : []);
    legacy.length > 0 && emit(
      this,
      "document-warning",
      `hiddenActions: English labels (${legacy.map((label) => `'${label}'`).join(", ")}) are deprecated and will be removed in the next release; use the stable ids from RIBBON_ACTION_IDS.`
    );
    let current2 = this.core.viewOptions.hiddenActions;
    next.length === current2.length && next.every((id, index) => id === current2[index]) || (this.core.viewOptions.hiddenActions = next, applyViewOptions(this.core));
  }
  /**
   * The host customisation (`WordCustomization`): `capabilities` (removing every UI path to
   * what is switched off), `ribbon.hiddenTabs` (native tabs to remove, `file` taking the
   * backstage with it), `backstage.extraPages` (host File tab pages) and
   * `contextMenu.extraCommands` (host context-menu commands). The object is applied when its
   * identity changes, so keep it stable; `null` restores the defaults.
   */
  get customization() {
    return this.core.viewOptions.customizationInput;
  }
  set customization(value) {
    setWordCustomization(this.core, value ?? null);
  }
  /** True after an edit until the document is saved through File > Save, `download()`, loaded or `markClean()`. */
  get dirty() {
    return this.core.dirtyState.dirty;
  }
  /**
   * Opens a file a host got from a `CloudFileProvider` (its own picker or a start page), exactly as
   * File > Open > OneDrive does: the file's name, read-only when `file.canEdit` is false, and Save
   * routed to `file.storage` until another document loads. A load failure is reported through
   * `document-error`. Does nothing when the host removed the Open command.
   */
  async openCloudFile(file) {
    await this.core.shell.chrome?.openCloudFile(file);
  }
  /** The body text selection, or null before a document is shown; `focusText` puts it back. */
  getTextSelection() {
    return textSelection(this.core);
  }
  /**
   * The body selection as the automation tools address text (`splitDocxRun`, `insertDocxField`,
   * `wrapDocxContentControl`, `findDocxText`): paragraph ids and run indexes as loading the file
   * `saveBytes()` writes gives them, offsets in the run's text. Null before a document is shown or
   * when an end is not in a body paragraph (a selection of table cells); headers, footers and notes
   * are not reached, the body keeping its own selection while one of them is edited.
   */
  getSelectionRange() {
    return selectionRangeOf(this.core);
  }
  /** Focuses the body text, with the selection at `range` (clamped to the document) when given. */
  focusText(range) {
    focusText(this.core, range);
  }
  /**
   * Scrolls to a field (`{ fieldInstanceId }`, simple or complex), a content control
   * (`{ contentControlId }`, or `{ contentControlTag }` for the first with that tag) or a paragraph
   * (`{ paragraphId }`) in the body, and in Print Layout highlights it for a moment. Changes
   * neither the document nor the selection. False when the document has no such target.
   */
  reveal(target) {
    return revealTarget(this.core, target);
  }
  /** Declares the current content saved, for hosts that persist the result of `save()` themselves. */
  markClean() {
    this.core.recovery?.saved(), this.core.dirtyState.set(false), this.core.shell.chrome?.setSaveState("saved");
  }
  /** Serialized document bytes: the loaded package's own writer, else a fresh DOCX from the model. */
  saveBytes() {
    return this.serializeDocument(false);
  }
  async serializeDocument(recovery, kind) {
    let { core } = this, pending = core.pendingWordDesign;
    if (pending) {
      let generation = core.fileGeneration;
      if (await pending, generation !== core.fileGeneration) throw new Error("The document changed during save.");
    }
    let loaded3 = core.loaded, requireCurrent = core.vba.saveCheckpoint(), saved = saveEditorModel(core, currentModel(core), kind), packageBytes = kind === "doc" ? await saved : await core.vba.save(saved, recovery), bytes = kind !== "doc" && loaded3?.encryptedSource ? await protectWordCopy(loaded3, packageBytes) : packageBytes;
    if (requireCurrent(), core.loaded !== loaded3) throw new Error("The document changed during save.");
    return bytes;
  }
  /** Hosts must keep the original when the writer cannot carry its VBA project. */
  get requiresMacroCopy() {
    return this.core.requiresMacroCopy;
  }
  get requiresSignatureCopy() {
    return this.core.requiresSignatureCopy;
  }
  get requiresConversionCopy() {
    return !!this.core.loaded?.requiresConversionCopy;
  }
  get requiresRecoveryCopy() {
    return !!this.core.recovery?.requiresCopy;
  }
  get macroSaveExtension() {
    return this.core.vba.savedExtension ?? (this.core.loaded?.encryptedSource ? this.core.wordExtension : void 0);
  }
  /** The saved document as a Blob. Does not change `dirty`; call `markClean()` after persisting it. */
  async save() {
    let bytes = await this.saveBytes();
    return wordBlob(bytes, await savedWordFileName(this.fileName, bytes));
  }
  /**
   * The document as a PDF with real text and vector graphics, paginated as Print Layout shows it
   * (Word's Save As PDF), without a dialog. The report lists what was approximated or left out.
   */
  async exportPdf(options) {
    let { editorPdf } = await import('./editor-pdf-S63BZKN2.js');
    return await this.core.updateFieldsBeforePrint(), editorPdf(this.core, options);
  }
  /** Saves and starts a browser download, then marks the document clean. */
  async download(fileName) {
    let name = fileName || this.fileName, source = this.fileName, copyOnly = this.requiresMacroCopy || this.requiresSignatureCopy || this.requiresRecoveryCopy || this.requiresConversionCopy, generation = this.core.fileGeneration, edited = false, changed = () => edited = true;
    this.addEventListener("document-change", changed);
    try {
      let bytes = await this.saveBytes(), target = await savedWordFileName(
        /\.[^./\\]+$/.test(name) ? name : `${name}.docx`,
        bytes
      );
      if (generation !== this.core.fileGeneration) return;
      downloadBytes(bytes, copyOnly ? wordCopyName(target, source) : target), !edited && !copyOnly && this.markClean();
    } finally {
      this.removeEventListener("document-change", changed);
    }
  }
};

// src/docx/element-lifecycle.ts
var DocxEditorLifecycle = class extends DocxEditorApi {
  /** The page shown in Print Layout (from 1); 1 in the views without pages. */
  getPage() {
    return wordPageStatus(this.core)?.current ?? 1;
  }
  /** The number of pages Print Layout shows (approximate pagination); 1 without pages. */
  getPageCount() {
    return wordPageStatus(this.core)?.total ?? 1;
  }
  /** Scrolls Print Layout to `page` (from 1, clamped to the pages); false in a view without pages. */
  goToPage(page) {
    return goToWordPage(this.core, page);
  }
  /** The next page in Print Layout; false on the last page or without pages. */
  nextPage() {
    let status = wordPageStatus(this.core);
    return !!(status && status.current < status.total) && this.goToPage(this.getPage() + 1);
  }
  /** The previous page in Print Layout; false on the first page or without pages. */
  previousPage() {
    let status = wordPageStatus(this.core);
    return !!(status && status.current > 1) && this.goToPage(this.getPage() - 1);
  }
  /** The zoom in percent (100 is actual size). */
  getZoom() {
    return wordZoom(this.core);
  }
  /**
   * Zooms to `percent`, clamped to the status bar's range (25 to 200), as a zoom the
   * reader chose: the automatic fit to a narrow window stops. False for a value that is not a number.
   */
  setZoom(percent2) {
    return setWordZoom(this.core, percent2);
  }
  /** One zoom step (10 percentage points) in. */
  zoomIn() {
    return stepWordZoom(this.core, 1);
  }
  /** One zoom step (10 percentage points) out. */
  zoomOut() {
    return stepWordZoom(this.core, -1);
  }
  /** Whether Undo would change the story being edited (false while read-only or loading). */
  canUndo() {
    return wordHistoryState(this.core).canUndo;
  }
  /** Whether Redo would change the story being edited (false while read-only or loading). */
  canRedo() {
    return wordHistoryState(this.core).canRedo;
  }
  /** Undoes the last edit, as Ctrl+Z does; false when nothing could be undone. */
  undo() {
    return this.canUndo() && runWordAction(this.core, { type: "history", key: "undo" });
  }
  /** Redoes the last undone edit, as Ctrl+Y does; false when nothing could be redone. */
  redo() {
    return this.canRedo() && runWordAction(this.core, { type: "history", key: "redo" });
  }
  /** `view` while the editor is read-only for any reason (the host's switch, a role, a lock), else `edit`. */
  getMode() {
    return this.core.readOnly ? "view" : "edit";
  }
  /**
   * Sets the host's read-only switch, as the Editing / Viewing button does, and reports
   * `readonly-change`. `edit` cannot lift a `viewer` role or another lock: `getMode()` then stays
   * `view`.
   */
  setMode(mode) {
    let { core } = this, readOnly = mode === "view";
    core.hostReadOnly !== readOnly && core.reportReadOnly(() => core.readOnly = readOnly);
  }
  /** The document view shown: `print` (Print Layout), `draft`, `web`, `read`, `outline` or `focus`. */
  getView() {
    return this.core.pages.views.active;
  }
  /** Switches the document view, as View > Views does; false for an unknown view. */
  setView(view) {
    return isDocumentView(view) ? (this.core.pages.setViewMode(view), true) : false;
  }
};

// src/docx/component.ts
async function openPdf(bytes) {
  let { convertPdf } = await import('ooxml-core/docx/pdf-convert'), converted = await convertPdf(bytes), session = await loadDocument(converted.docx);
  return session.model.warnings.unshift(...converted.warnings), { ...session, requiresConversionCopy: true };
}
var DocxEditorElement = class extends DocxEditorLifecycle {
  get wordDesignPreferences() {
    return this.core.wordDesignPreferences;
  }
  set wordDesignPreferences(value) {
    this.core.wordDesignPreferences = value, this.core.refreshControls();
  }
  /** Host names of the video sites Insert > Online Video may embed; the command is hidden without any. */
  get onlineVideoHosts() {
    return this.core.onlineVideoHosts;
  }
  set onlineVideoHosts(value) {
    this.core.onlineVideoHosts = [...value ?? []], this.core.refreshControls();
  }
  /**
   * The host's video search for Insert > Online Video (bring your own, none by default). Only the
   * words the user searches for are sent to it; `onlineVideoHosts` still decides what may embed.
   */
  get onlineVideoSearch() {
    return this.core.onlineVideoSearch;
  }
  set onlineVideoSearch(value) {
    this.core.onlineVideoSearch = value ?? void 0;
  }
  /**
   * The host's store for building blocks shared by every document (Word's Building Blocks.dotx).
   * Without one, Quick Parts are saved only in the document's glossary.
   */
  get buildingBlocksStore() {
    return this.core.buildingBlocks.store;
  }
  set buildingBlocksStore(value) {
    this.core.buildingBlocks.store = value ?? void 0;
  }
  /**
   * The host's signing key for Insert > Signature Line > Sign and double-clicking a signature
   * line: the signer's certificate and a function that signs bytes (Web Crypto, a token, a
   * server). The editor never reads a certificate store. Without one, signing is unavailable.
   */
  get documentSigner() {
    return this.core.documentSigner;
  }
  set documentSigner(value) {
    this.core.documentSigner = value ?? void 0, this.core.refreshControls();
  }
  /** Attributes mirrored to the editor's public properties. */
  static get observedAttributes() {
    return [...DOCX_EDITOR_ATTRIBUTES];
  }
  core = new EditorCore(this);
  passwordPrompt;
  recovery = this.core.recovery = new FileRecovery("docx", {
    element: this,
    storage: () => this.core.cloudFile?.storage ?? this.storage,
    canRecover: () => !this.core.loading && !this.core.loaded?.encryptedSource && !this.core.readOnly && !this.core.collab.active && !this.core.viewOptions.customization.fileCommands.has("save"),
    dirty: () => this.dirty,
    requiresCopy: () => this.requiresMacroCopy || this.requiresSignatureCopy || this.requiresConversionCopy,
    snapshot: () => this.serializeDocument(true),
    report: (message, failed) => {
      failed && alertDialog({
        title: optionStrings[this.core.locale].AutoRecover ?? "AutoRecover",
        message,
        host: this
      });
    },
    locale: () => this.locale,
    t: (text) => optionStrings[this.core.locale][text] ?? text
  });
  shellApi = {
    setReadOnly: (readOnly) => {
      this.readOnly = readOnly;
    },
    setDocumentModel: (model) => {
      this.documentModel = model;
    },
    load: (bytes, name, cloud) => this.openBytes(bytes, name, cloud),
    saveBytes: (kind) => kind ? this.serializeDocument(false, kind) : this.saveBytes(),
    exportPdf: (options) => this.exportPdf(options)
  };
  /** Internal seams that in-repo tests reach for; not public API. */
  get view() {
    return this.core.view;
  }
  get inserts() {
    return this.core.inserts;
  }
  /**
   * Applies the attribute as it is now: a change made inside another element reaction is reported
   * late, after newer writes, and its own value would undo them.
   */
  attributeChangedCallback(name) {
    name === "read-only" && this.core.reflectingReadOnly || isDocxEditorAttribute(name) && applyAttribute(this, name, this.getAttribute(name));
  }
  get reviewAuthor() {
    return this.core.reviewAuthor;
  }
  set reviewAuthor(value) {
    this.core.reviewAuthor = value || DEFAULT_REVIEW_AUTHOR, reflectAttribute(this, "review-author", this.core.reviewAuthor);
  }
  /** How tracked changes are displayed. Defaults to All Markup (`all`). */
  get reviewDisplay() {
    return this.core.reviewDisplayMode;
  }
  set reviewDisplay(value) {
    this.core.setReviewDisplay(value);
  }
  /** File name shown in the title bar and used for downloads from the built-in File commands. */
  get fileName() {
    let { chrome } = this.core.shell;
    return chrome?.fileName ?? this.core.pendingFileName ?? DEFAULT_FILE_NAME;
  }
  set fileName(value) {
    let { chrome } = this.core.shell;
    chrome ? chrome.fileName = value : this.core.pendingFileName = value, reflectAttribute(this, "file-name", this.fileName);
  }
  /** `light`, `dark`, or `auto` (default, inherits the Office theme, then follows the OS). Reflected to the `theme` attribute. */
  get theme() {
    return this.core.theme;
  }
  set theme(value) {
    let previous = this.core.theme;
    this.core.theme = normalizeThemeMode(value), reflectAttribute(this, "theme", this.core.theme), this.core.theme !== "auto" ? this.setAttribute("data-office-theme", this.core.theme) : previous !== "auto" && this.getAttribute("data-office-theme") === previous && this.removeAttribute("data-office-theme");
  }
  /** Token overrides applied as inline `--dve-*` custom properties on the host. */
  get themeColors() {
    return this.core.themeColors;
  }
  set themeColors(value) {
    this.core.themeColors = value, this.core.appliedThemeVars = applyThemeColors(this, this.core.appliedThemeVars, value);
  }
  get locale() {
    return this.core.locale;
  }
  set locale(value) {
    let { core } = this, { toolbar, searchPanel, review, chrome, canvas, paper } = core.shell, previous = core.locale;
    core.locale = normalizeEditorLocale(value), core.locale !== previous && core.pages.relayout(), toolbar && setRibbonLocale(toolbar, core.locale), searchPanel?.setLocale(core.locale), core.parts.render(canvas, paper), review?.setLocale(core.locale), chrome?.setLocale(core.locale), core.inserts.setLocale(core.locale), core.formatDialogs.setLocale(core.locale), applyShellLabels(this, paper, core.locale), core.view?.updateState(core.view.state), core.refreshControls(), core.collab.presence?.relocalize(), core.collab.yjs && core.view && core.view.dispatch(docxCollaborationStack().refreshWordYjsPresence(core.view.state)), reflectAttribute(this, "locale", core.locale);
    let asked = core.locale;
    hasEditorStrings(asked) || loadEditorStrings(asked).then(
      () => {
        this.core.locale === asked && (this.locale = asked);
      },
      () => {
      }
    );
  }
  get documentModel() {
    return this.core.model;
  }
  set documentModel(value) {
    this.assertDocumentReplaceable();
    let seed = value ? { model: value, effectName: void 0 } : wordDesignSeed(createDocument(), this.core.wordDesignPreferences);
    this.replaceDocument(seed.model), this.core.shell.chrome?.setSaveState("saved"), this.isConnected && renderDocument(this.core), restoreWordDesignEffect(this.core, seed.effectName), refreshDocxWebfonts(this.core), this.core.room.resume(), this.reportLoaded("model");
  }
  /**
   * Applies `model` to the document shown as one change, where assigning `documentModel`
   * replaces the document: only the blocks that differ change (one transaction), the selection
   * is mapped through it, nothing scrolls, the user's own edits stay in the undo history (the
   * change itself is not in it), `document-change` and `dirty-change` follow as for an edit, and
   * the print layout keeps its page and zoom. The parts the body does not hold (styles,
   * numbering, sections, headers and footers, notes, settings) are the new model's. Content
   * control locks do not apply: the host fills locked controls. Before a document is shown,
   * while one loads, or when another guard refuses the change (Restrict Editing, a table whose
   * structure is locked), it does what assigning `documentModel` does. Throws while
   * collaborating.
   */
  applyDocumentModel(model) {
    let { core } = this;
    if (core.collab.active) throw new Error("Stop collaboration before applying a document model.");
    core.view && !core.view.isDestroyed && !core.loading && applyModelEdit(core, model) || (this.documentModel = model);
  }
  get readOnly() {
    return this.core.readOnly;
  }
  /** True when the document cannot be edited: this switch, a `viewer` role or `capabilities.edit` off. */
  set readOnly(value) {
    this.core.readOnly = !!value, this.core.applyReadOnly();
  }
  /**
   * Shares the loaded document in a room while set; `null` leaves (see
   * `DocxCollaborationOptions`). A document loaded later is shared too: the editor leaves
   * before it is replaced and rejoins after. With `intent: 'join'` an empty room is never seeded.
   * Race: with the default `create`, two windows that open one empty room at the same moment both
   * seed it and the room holds both bodies, so give exactly one window `create` and the others
   * `join`. A room name is also the Word `documentId`: nothing verifies that every window
   * loaded the same source package. A viewer `user.role` blocks local edits (advisory).
   * Leaving keeps the content; a session the editor opened is destroyed, a host `session` is not.
   */
  get collaboration() {
    return this.core.room.wanted ?? null;
  }
  set collaboration(value) {
    this.core.room.want(value ?? void 0);
  }
  stopAddIns;
  stopChartPainter;
  stopDiagramPreview;
  leaving;
  releasingFonts;
  connectedCallback() {
    if (clearTimeout(this.leaving), this.leaving = void 0, clearTimeout(this.releasingFonts), this.releasingFonts = void 0, this.core.hostFonts.set(this.core.fontsOption), installOfficeUiThemeFor(this), !this.core.shell.paper && !this.core.loadGeneration && this.core.wordDesignPreferences) {
      let seed = wordDesignSeed(this.core.model, this.core.wordDesignPreferences);
      this.core.model = seed.model, restoreWordDesignEffect(this.core, seed.effectName);
    }
    buildShell(this.core, this.shellApi), this.core.vba.mount(), renderDocument(this.core), this.recovery.connect(), this.shadowRoot && (this.stopAddIns = watchWordAddIns(this.shadowRoot, this.core)), this.stopChartPainter ??= onDocxChartPainter(() => this.core.repaintCharts()), this.stopDiagramPreview ??= onDocxDiagramPreview(() => this.core.pages.relayout()), this.core.room.resume();
  }
  disconnectedCallback() {
    this.passwordPrompt?.abort(), this.recovery.disconnect(), this.stopAddIns?.(), this.stopChartPainter?.(), this.stopChartPainter = void 0, this.stopDiagramPreview?.(), this.stopDiagramPreview = void 0;
    let { core } = this;
    core.vba.dispose(), core.pages.views.disconnect(), core.mailings?.disconnect(), closeRibbonPopover(this), closeRibbonOverflow(this), closeWordCount(this), core.shell.contextMenu?.close(false), core.readAloud.stop(), this.releasingFonts ??= setTimeout(() => {
      this.releasingFonts = void 0, this.isConnected || core.hostFonts.set(null);
    }), core.shell.surfaceNavigation?.(), delete core.shell.surfaceNavigation, core.shell.printStoryEditing?.(), core.shell.printNoteEditing?.(), core.shell.printFloats?.destroy(), delete core.shell.printFloats, drawTab()?.destroyDraw(core), core.shell.printEditing?.destroy(), delete core.shell.printEditing, core.shell.printLayout?.disconnect(), core.collab.presence?.leave(), core.collab.yjs ? this.leaving ??= setTimeout(() => {
      this.leaving = void 0, this.isConnected || core.room.suspend();
    }) : core.room.suspend(), core.detachedState = core.view?.state, core.view?.destroy(), core.view = void 0, releaseStateCaches(), core.imageMedia.release(), core.shell.chrome?.backstage.destroy(), releaseDetachedStyles(this);
  }
  async load(input, fileName) {
    await this.openBytes(input, fileName ?? this.getAttribute("file-name") ?? void 0);
  }
  /**
   * Shows `bytes`, an edited copy of the open document, as a change of it (see
   * `ReplaceableContent`): the file keeps its name, storage and recovery data, the selection and
   * scroll position stay, and the document is left dirty. The undo history starts afresh.
   */
  async replaceContent(bytes) {
    let { core } = this, { revision, loadGeneration } = core, { replaceWordContent } = await import('./replace-content-46EKASA4.js');
    await replaceWordContent(
      core,
      { revision, loadGeneration },
      (replacement) => this.openBytes(bytes, void 0, void 0, void 0, replacement)
    );
  }
  async openBytes(input, fileName, cloud, restored, replacement) {
    let { core } = this;
    this.assertDocumentReplaceable();
    let restoring = !!restored, protectOriginal = restoring && (this.requiresConversionCopy || this.requiresMacroCopy || this.requiresSignatureCopy || !!core.loaded?.vba?.hasProject || !!core.model?.signatures), generation = ++core.loadGeneration, shown = false;
    this.passwordPrompt?.abort(), core.loading = true, core.readAloud.stop(), core.refreshControls();
    try {
      let bytes = input instanceof Uint8Array ? input : new Uint8Array(input), { limits } = this, parsing = isPdfBytes(bytes) ? openPdf(bytes) : loadDocument(input, limits === void 0 ? {} : { limits }).catch(async (error) => {
        if (replacement || !isOoxmlCryptoError(error) || error.code !== "password-required" || !this.isConnected || generation !== core.loadGeneration)
          throw error;
        let controller = new AbortController();
        this.passwordPrompt = controller;
        try {
          let { openProtected } = await import('./open-protected-UGGXNFV3.js');
          return await openProtected(this, bytes, limits, core.locale, controller.signal);
        } finally {
          this.passwordPrompt === controller && (this.passwordPrompt = void 0);
        }
      }), [session] = await Promise.all([
        parsing,
        hostFontsSettled(core.hostFonts).then(() => {
          !isPdfBytes(bytes) && generation === core.loadGeneration && core.webfonts.prefetch(this.ownerDocument, input);
        })
      ]);
      if (generation !== core.loadGeneration || (await core.webfonts.prepare(this.ownerDocument, session.model), generation !== core.loadGeneration)) return;
      replacement?.begin(session), core.imageMedia.release(), this.replaceDocument(session.model, session, !1, !!replacement), (session.vba?.hasProject || session.vba?.suspicious) && core.vba.document(
        {
          bytes: session.convertedVbaPackage ?? (() => bytes),
          suspicious: session.vba.suspicious
        },
        !0
      ), fileName && (this.fileName = fileName), cloud && (core.cloudFile = { storage: cloud.storage, canEdit: cloud.canEdit }, core.reportReadOnly()), replacement || core.shell.chrome?.setSaveState("saved"), this.isConnected && renderDocument(core), shown = !replacement;
    } catch (cause) {
      let error = cause instanceof Error ? cause : new Error(String(cause));
      throw generation === core.loadGeneration && error.name !== "AbortError" && emit(this, "document-error", error), error;
    } finally {
      generation === core.loadGeneration && (core.loading = false, core.refreshControls(), core.room.resume());
    }
    generation === core.loadGeneration && (shown && this.reportLoaded(cloud ? "cloud" : "file"), fileName && (this.recovery.opened(
      {
        name: fileName,
        original: input instanceof Uint8Array ? input : new Uint8Array(input),
        protectOriginal: protectOriginal || restoring && !!core.loaded?.vba?.hasProject,
        restore: (bytes, entry) => this.openBytes(bytes, fileName, cloud, entry)
      },
      restored
    ), restoring && (core.shell.chrome?.setSaveState("dirty"), core.notifyChange())));
  }
  setLoadedDocument(session) {
    this.assertDocumentReplaceable(), this.replaceDocument(session.model, session), (session.vba?.hasProject || session.vba?.suspicious) && this.core.vba.document(
      {
        bytes: session.convertedVbaPackage ?? (() => session.save(session.model)),
        suspicious: session.vba.suspicious
      },
      true
    ), this.isConnected && renderDocument(this.core), refreshDocxWebfonts(this.core), this.core.room.resume(), this.reportLoaded("model");
  }
  /** Join only after loading the authority's matching document snapshot and version. */
  startCollaboration(config) {
    let { core } = this;
    if (core.collab.active) throw new Error("Stop the current collaboration session first.");
    if (!core.view) throw new Error("Mount and load the document before starting collaboration.");
    core.collab.start(config), core.loadGeneration++, core.fileGeneration++, core.detachedState = void 0, renderDocument(core);
  }
  getPendingCollaboration() {
    return this.core.pendingCollaboration();
  }
  receiveCollaboration(batch) {
    let { collab, view } = this.core;
    if (!collab.client || !view) throw new Error("No mounted collaboration session.");
    let result = collab.client.receive(view.state, batch);
    return result.status === "applied" && this.core.applyTransaction(result.transaction, true), result.status;
  }
  /** Stopping with pending edits requires an explicit discard of the transport queue. */
  stopCollaboration(discardPending = false) {
    let { core } = this, state = core.view?.state ?? core.detachedState;
    if (!discardPending && state && core.collab.client?.pendingStepCount(state))
      throw new Error(
        "Acknowledge pending collaboration edits before stopping, or explicitly discard the queue."
      );
    core.room.stop(), leaveYjs(core);
  }
  /** `document-load`: the document now shown is ready for the host. */
  reportLoaded(source) {
    emit(this, "document-load", { model: this.core.model, fileName: this.fileName, source });
  }
  assertDocumentReplaceable() {
    if (this.core.room.suspend(), this.core.collab.active)
      throw new Error("Stop collaboration before replacing the document.");
  }
  /** Swaps in a new model (and the session that produced it) and invalidates in-flight loads. */
  replaceDocument(model, session, bumpGeneration = true, sameFile = false) {
    let { core } = this;
    if (this.passwordPrompt?.abort(), core.vba.document(
      session?.basicSource ? { basic: "text", bytes: session.basicSource } : void 0
    ), sameFile || (core.fileGeneration++, core.mailings?.disconnect(), delete core.mailings, this.removeAttribute("data-highlight-merge-fields"), this.recovery.reset()), core.readAloud.stop(), core.detachedState = void 0, bumpGeneration && core.loadGeneration++, bumpGeneration && (core.loading = false), core.pendingWordDesign = void 0, core.loaded = session, core.model = model, !sameFile) {
      core.trackingAtOpen = {
        ...model.trackChanges !== void 0 && { trackChanges: model.trackChanges },
        ...model.trackFormatting !== void 0 && { trackFormatting: model.trackFormatting }
      };
      let signed = model.signatures?.state;
      core.signatureLocked = signed === "verified" || signed === "verified-untrusted", core.endCloudFile();
    }
    core.inserts.reset(), drawTab()?.resetDraw(core), core.formatDialogs.closeAll(), core.shell.printLayout?.reset(), sameFile || core.dirtyState.set(false);
  }
}, defineDocxEditor = definer("docx-editor", () => DocxEditorElement);
function registerDocxEditor() {
  defineDocxEditor();
}
registerDocxEditor();

export { DocxEditorElement, prepareDocxCollaboration, provideDocxCollaborationStack, registerDocxEditor };
