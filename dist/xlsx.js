import { commitPending, canEditNow, formatCellsOperations, actionContext } from './chunk-LMV3ELI2.js';
import { selectedDrawings, selectDrawing, selectedGroupChild, selectGroupChild, setDrawingSelection } from './chunk-TQ3S3PT2.js';
import { provideCustomization, EMPTY_EXCEL_CUSTOMIZATION, resolveExcelCustomization, customizationOf, hostMenu, followHelpLink } from './chunk-CGNP62JI.js';
import { ribbonIcon, closeRibbonPopover, openMenu, arrowNavigation, mountPopover, openColorGrid, cssColor, openList, excelColorGrid, excelGridValue, pickedExcelColor } from './chunk-MWGU7545.js';
export { registerRibbonIcon } from './chunk-MWGU7545.js';
import { chartSeriesCommand, chartAreaCommand } from './chunk-PMQ7DCUC.js';
import { loadChartUiKit, loadedChartUiKit } from './chunk-RJWGCC4B.js';
import { closeContextMenu, createPivotFieldsPaneSlot, contextMenuModel, menuEntries, provideContextMenuHost, openContextMenu, pivotAnalyzeCommands, patchCommand, multiRows, pivotEdit } from './chunk-JO2VRKC6.js';
import { PIVOT_CHART_FIELDS, pivotCommands } from './chunk-NX7OJ4HQ.js';
import { confirmDialog as confirmDialog$1, textPrompt, numberPrompt, pickDialog } from './chunk-NRC5S5AV.js';
import { ensureStyle, h, nextFrame, place, viewOf, showPopupAt, toggleClass, svgNode } from './chunk-ZO2SCGFY.js';
import { excelAddInSelection, savedErrorRules, excelProofing, updateCellSpellcheck, addInCommands, saveUserSortList, userSortLists } from './chunk-ZABE4ABZ.js';
import { csvImportOptions } from './chunk-FYG2QEIY.js';
import { referenceTyped, rangeShown, formulaShown, formulaTyped, referenceListShown, r1c1Base, referenceShown, rangesAnchor, usesR1C1, referenceListTyped } from './chunk-CJMPS4RE.js';
import { selectedPivot, assertPivotEditingAvailable } from './chunk-43JYBO5P.js';
import { insertCommands, pickImage, CHART_TYPES, selectedSvg } from './chunk-RKFWYSEW.js';
import { textInput, invalid, field, el, textArea, checkbox, fieldset, select, row, tabs, listBox, text, radios, numberInput, panel, nextId } from './chunk-WF4LZ3FD.js';
import { showDialog, button } from './chunk-HTFW6GJW.js';
import { selectionPaneFrame } from './chunk-HUY2X63O.js';
import { DrawState, inkPensLabels } from './chunk-4XHYNS4M.js';
import './chunk-LBNASNNP.js';
import { trackPointerGesture } from './chunk-QI4L2WXK.js';
import { assertReplaceable, isReplacementRefusal } from './chunk-X7BQSM3D.js';
import { FileRecovery, statusLayout, watchStatusWidth } from './chunk-J4XFAMUY.js';
import { createQuickAccessPreferences, createQuickAccessToolbar } from './chunk-QXUZVJLI.js';
import './chunk-WFDL47XY.js';
import './chunk-ZO4V4SWP.js';
import './chunk-4KOXU7WR.js';
import './chunk-T6EMGSYR.js';
import { zhShapes, esShapes, deShapes, frShapes, enShapes } from './chunk-IQYJ42MR.js';
import { releaseDetachedStyles, attachShareDialog, createSignatureChrome, hasOwnClipboard, refuseDragOut, prefetchWebfontsLazily, prepareWebfontsLazily, connectedServicesLabels, signaturePanel } from './chunk-HJEASPVI.js';
import { effectiveFontDownloads, fontDownloadLock, FONT_DOWNLOADS_DEFAULT } from './chunk-ZTMS5MDP.js';
import './chunk-4W2AFXBW.js';
import { syncGoogleWebfontStylesheet, webfontRunsKey } from './chunk-47WTSTKU.js';
import { ProductVba, requestVbaCommand } from './chunk-B7NSABTB.js';
import './chunk-YCUAR3BN.js';
import { registerInkElements } from './chunk-2EHTBTAG.js';
import { inkMathRecognizer } from './chunk-GPGCR2NA.js';
import { createHostBackstagePages, applyHostRibbonTabs } from './chunk-IKIYZBGE.js';
import './chunk-4XU3UNPE.js';
import { syncInstalledRibbonTabs, syncRibbonAddIns } from './chunk-NUGU4KG5.js';
export { RIBBON_ADD_IN_EVENT } from './chunk-NUGU4KG5.js';
import { watchOfficeAddIns } from './chunk-5TRTA4XT.js';
import './chunk-5BZ4E2YZ.js';
import './chunk-KT26QDBU.js';
import './chunk-N5B4LMLZ.js';
import './chunk-XWEBDG7R.js';
import { createRibbonOverflow, defineBackstage, defineRibbon, defineRibbonActions, defineTitleBar, defineStatusBar, defineZoomSlider, saveProgressLabel, defineConnectedServices, defineAccount, defineOpenPlaces, runKeyTips, assignKeyTips, wireTabDrag, createLiveColorInput, handleLiveColorEvent } from './chunk-H3QEETLK.js';
import { mentionQueryAt, insertMention } from './chunk-TZ2VVY2T.js';
import './chunk-SYGHA7SR.js';
import './chunk-2TCULM42.js';
import { defineGallery } from './chunk-CKDVQ2AH.js';
import './chunk-U4YVPWTS.js';
import './chunk-TETCYCAV.js';
import { range_control_default, chartSpaceTargetOptions, translateChartFormatText } from './chunk-3XKF7JBA.js';
import './chunk-MZGVOHL4.js';
import { hideFromTopLayer, centreInList, showInTopLayer } from './chunk-QHBIZZ3I.js';
import './chunk-7X42NJZ3.js';
import './chunk-4INH5I6K.js';
import { hostFontsSettled, onFontSetChange, nameHostFonts } from './chunk-XGNGEFUC.js';
import './chunk-DHWAV7LQ.js';
import './chunk-MWREP5AP.js';
import './chunk-HN33O5PV.js';
import { pictureSvg } from './chunk-A4IPOXYP.js';
import { needsPicturePixels, pictureEffectFilter } from './chunk-ETPATENI.js';
import { parseSvgPreview } from './chunk-WC5W64BE.js';
import { requiresConversionCopy, emit, emitEvent, blobFor, withExtension, openedFormat, needsExcelPackage, keepSaveFormat, saveExtension, currentExtension, extensionOf, binaryCopyExtension, convertedSource, workbookMime, downloadBytes, rememberSaveFormat, changePackageFormat, announceFileCommand, pickFile } from './chunk-KELTLSIO.js';
export { XLSX_EDITOR_EVENTS } from './chunk-KELTLSIO.js';
import { legacyThemeAliases, legacyThemeBridge, installOfficeUiThemeFor } from './chunk-EI3LIISV.js';
import './chunk-CTSB7KYE.js';
import './chunk-MAEH2HZS.js';
import { confirmDialog } from './chunk-UBTDBINW.js';
import { modalFocusableElements, modalActiveElement } from './chunk-CNLG6MPB.js';
import './chunk-LC3J4FK3.js';
import './chunk-5M7LW5LN.js';
import { registerIcon, createIconSvg } from './chunk-BLDJNF5J.js';
import { definePresence } from './chunk-442Y4HNT.js';
import { withTokens, definer } from './chunk-RC3W3CDI.js';
import './chunk-O2P4IQXC.js';
import { SPECIAL_CODES, FRACTION_CODES, translate, AUTOSUM_FUNCTIONS, SHEET_ICONS, normalizeEditorLocale, normalizeThemeMode, applyThemeColors, parseSelectionRef, selectionRef, sheetBaseName, fontCommands, alignmentCommands, numberCommands, editBridge, FONT_SIZES, FONT_NAMES, style, activeRef, numberFormatOptions, selectionFormatting, DirtyState, createCommandRegistry, createDialogRegistry, auditState, createSelectionModel, SheetSelections, translator, initialSelection, STRINGS, loadEditorStrings, target, historyOf, onRibbonTabsChange, ribbonTabs, commandsOnlyInTabs, noteFunctionUse, recentFunctions, CellViewCache, QUADRANTS, onAuditChange, findErrorsInRange, columnHeaderHeight, rowHeaderWidth, GridGeometry, cellRange, scrollToReveal, buildItems, fitNumber, cssFont, clampAddress, selectCell, movingEnd, extendSelection, moveWithinSelection, rowsRange, colsRange, ALL_RANGE, drawingHidden, isTabHidden, selectTab, setTabHidden, tabButton, searchCommands, canHideDrawing, sheetLocked, stepMatch, validateReplacements, isSingleCell, spanRange, selectionCellCount, setSelectionPane, addRange, TEMPLATES, formatNumber, createTemplateWorkbook, fillPaint, iconSvg, colSelected, rowSelected, textDecoration, justify, alignItems, textAlign, hasBorders, edgeCss, diagonalSvg, isMenuSeparator, unavailableReason, registerRibbonTabs, installFormatPainter, clipboardCommands, cellCommands, editingCommands, pageLayoutCommands, pageBreakCommands, formulaCommands, dataCommands, connectionCommands, whatIfCommands, contextualCommands, reviewTab, viewTab, helpTab, editing, icon, DATA_BAR_COLORS, dataBarRule, COLOR_SCALES, colorScaleRule, iconSetRule, tableAt, viewing, canReorderGroupChild, nextGroupName, canGroupDrawings, canRegroupDrawings, canUngroupDrawing, timelineSourceAt, slicerSourceAt, activeSmartArt, rowsOf, colsOf, activeTable, activeChart, editChart, UNSET, removeWatch, setWatchWindowOpen, BORDER_PRESETS, ORIENTATIONS, ACCOUNTING_FORMATS, themePresetItems, themePaletteItems, themeFontItems, loadThemeEffectItems, themeEffectItems, MARGIN_PRESETS, PAPER_SIZES, FUNCTION_MENUS, MORE_FUNCTION_CATEGORIES, functionsIn, activeSlicer, activeTimeline, activeStyle, drawingHasSharedMember, canRotateDrawing, replaceAllValidated, findDefinedName, selectSpecial, insertFunctionCall, guessHeader, regionOf, suggestForecastEnd, FORECAST_AGGREGATIONS, fitFillTrend, HIGHLIGHT_STYLES, addWatch, ICON_SETS, TABLE_STYLES, tableStylePreview, nameForRange, resolveNameBox, absoluteReference, nameBoxNames, orderFrom, parseSheetReference, createForecastSheet, ForecastError, forecastMessage, createScenarioSummary, detectCategory, CATEGORIES, TIME_CODES, DATE_CODES, DEFAULT_OPTIONS, cellStyleItems, SYMBOLS, buildCode, dxfCss, negativeCodes, iconCount, iconThresholds, replaceOneValidated } from 'ooxml-core/xlsx/ui';
export { EDITOR_LOCALES, EXCEL_CAPABILITY_IDS, THEME_KEYS, normalizeEditorLocale, registerRibbonTabs, themeToCssVars, darkTheme as xlsxDarkTheme, lightTheme as xlsxLightTheme } from 'ooxml-core/xlsx/ui';
import { createWorksheet, hasDetachedVbaEdits, requiresMacroCopy, nextSheetName, cellInputText, workbookModulePlan, bindWorksheetModules, worksheetModulePlan, cellError, needsCalculationOnOpen, prepareWorkbookFormulas, calculateOnOpen, createEditSession, approximateMeasure, workbookFontFamily, worksheetBindingKey, addedWorksheetModules, saveXlsx, createWorkbook, MAX_ROW, MAX_COL, FUNCTION_CATALOG, collectWorkbookWebfontRuns, workbookHasCharts, createGridMetrics, splitToPx, splitAtCell, mergeAt, splitVisible, visibleCells, getCell, correctCellInput, closeParens, isFormulaText, parseCellInput, formatAddress, formulaFromR1C1, referenceTarget, navigate, controlPreviewDataUrl, drawingMacro, anchorToPixelBox, drawingNeedsGeometry, currentXlsxGeometryKit, currentXlsxShapePaintKit, loadXlsxGeometryEngine, loadXlsxShapePaintEngine, createRefEvaluator, withChartUserShapes, CHART_FILL_PARTS, selectionOfPeriods, pixelBoxToAnchor, listValidationOptions, validationAt, getValue, tableAutoFilter, tableFilterBounds, hasFilterCriteria, accessibleWindow, columnLabel, cellKey, resolvePasteOptions, styleAt, effectiveStyleId, loadXlsxChartEngine, prepareFormula, nameAtCaret, functionMatches, callAtCaret, acceptsReference, formatRange, formulaToR1C1, splice, translateFormula, pictureFramePath, shapeShadow, drawingSchemeColors, shapeStroke, slicerStyleColors, slicerGeometry, timelineGeometry, TIMELINE_PERIOD_WIDTH, TIMELINE_METRICS, controlPreviewSvg, controlStateIn, controlListItems, formControlSvg, inkObjectSvg, groupDrawingMacros, shapeSvg, shapeEquationTargets, loadXlsxSmartArtEngine, pivotChartTable, pivotChartButtons, pivotFieldLayout, pivotAreaItems, controlLinkCell, controlValueAtFraction, timelineView, slicerItems, selectionAfterClick, isCellError, filterMenuModel, displayText, describeCell, formatR1C1Address, layoutRemoteSelections, parseHtmlTable, CUT_MULTIPLE, toggleAbsolute, rangeContains, printRange, selectionStats, formatSelectionStat, applyCalculatedCells, coloredReferences, syntaxParams, activeParam, applyControlAction, iconFilterCriteria, checklistCriteria, pageBreakPreview, pxToSplit, pasteAreas, normalizeRange, currentRegion, autoFitColumnWidth, recoverableWorksheetModules, paginateWorksheet, loadXlsx, colorFilterCriteria, clampSplitBar, pageHeaderFooter, createPrintMergeIndex, tableStyles, cellView, pixelsToColumnWidth, renderHeaderFooterRuns, planBreakDrag, resizePrintArea, headerFooterPicture, sheetByName, loadedXlsxGeometryKit, IMAGE_EXTENSIONS, pivotRowFields, pivotColumnFields, validateSheetName, DEFAULT_COL_WIDTH, validateTableName, parseRange, pageViewLayout, pageOfCell, resolveColor, formatValue, isDateFormat, pictureAnchorAt, hasSparklineAt, sheetSparklineGroups, selectedSparklineGroups, FormulaStepper, findErrors, adjacentIssue, withIgnoredError, parseNumberText, quoteSheetName, validateDefinedName, usedRange, pivotTableAt, pivotGroupableFields, pivotGroupableDateFields, PIVOT_DATE_UNITS, pivotSubtotalFields, PIVOT_SUBTOTAL_ORDER, slicerConnections, bandShiftAllowed, bandShiftUnmerges, decodeCondition, customFilter, topFilterCriteria, parseAddress, parseInputCell, serialToDate, xlsxChartEngineReady, rangesIntersect, watchExists, describeWatch, watchValueText, SLICER_STYLE_NAMES, slicerStyleLabel, slicerStylePreview, DEFAULT_THEME, pageViewCellRect, dateToSerial, verifySheetPassword, verifyWorkbookPassword, loadedXlsxChartKit, commentMentionSpans, moveSpans, defaultFieldGroup, defaultDateGroup, dateGroupDays, pivotIsoToSerial, fieldSubtotalFunctions, printTitles, formatPrintTitleSpan, parsePrintTitleSpan, parseBreakPositions, splitFixedWidth, splitDelimited, scenariosOf, previewScenario, customViewsOf, parseSortList, PAGE_VIEW_GAP, headerFooterKey, splitHeaderFooter, pivotSerialToIso, BUILTIN_NUMBER_FORMATS, BUILT_IN_SORT_LISTS, composeHeaderFooter, sortChoices, pixelsToEmu, pageViewHit, resizedFrameAnchor } from 'ooxml-core/xlsx';
import { documentSaveReason, saveToStorageResult, documentSaveMeta, PEOPLE_RESULT_LIMIT, normalizePersonRecords } from 'ooxml-core/embedding';
import { pictureUrl, hyperlinkPolicy } from 'ooxml-core/opc';
import { resolveGoogleFontsCss2Base, OFFICE_SYMBOL_FONTS, parseOfficeSymbolCode, officeSymbolFontGlyphs } from 'ooxml-core/text';
import { DIAGRAM_DESIGN_COMMANDS, DIAGRAM_ADD_SHAPE_LABEL, DIAGRAM_DESIGN_GROUPS, DIAGRAM_ADD_SHAPE_COMMANDS } from 'ooxml-core/diagram/ui';
import { parseChartFormatTargetKey, chartFormatTargetKey } from 'ooxml-core/chart';
import { SHAPE_PALETTE, inspectRasterImage, imageContentType, resolveDrawingOuterShadow } from 'ooxml-core/drawingml';
import { imageRectFromCrop, applyResize, applyDragDelta } from 'ooxml-core/geometry';

// raw-css:src/xlsx/theme/shell.css?raw
var shell_default = `/* Frame, title bar and status bar. Mirrors docx-viewer's chrome (styles/base.css,
   chrome-titlebar.css, status-dialogs.css) with --xve-* tokens. */
:host {
	--xl: var(--xve-primary, var(--office-accent));
	--xl-strong: color-mix(in srgb, var(--xve-primary, var(--office-accent)) 70%, #000);
	--xl-soft: color-mix(in srgb, var(--xve-primary, var(--office-accent)) 12%, transparent);
	--accent-soft: var(--xl-soft);
	--ink: var(--xve-foreground, var(--office-foreground));
	--muted: var(--xve-muted-foreground, var(--office-muted-foreground));
	--line: var(--xve-border, var(--office-border));
	/* Form control boundaries (combo boxes, fields): 3:1 against the chrome. */
	--control-line: var(--xlsx-theme-input);
	--surface: var(--xve-card, var(--office-surface));
	--chrome: var(--xve-background, var(--office-background));
	display: block;
	box-sizing: border-box;
	width: 100%;
	height: 100%;
	min-height: 0;
	color: var(--ink);
	font: var(--office-font-size, 13px)/var(--office-line-height, 1.4)
		var(--xve-font, var(--office-font, system-ui, sans-serif));
}
.xve-frame {
	position: relative;
	display: flex;
	box-sizing: border-box;
	width: 100%;
	height: 100%;
	min-height: 0;
	min-width: 0;
	flex-direction: column;
	overflow: hidden;
	background: var(--surface);
}
:focus-visible {
	outline: 2px solid var(--xve-ring, var(--office-ring));
	outline-offset: 1px;
}
[hidden],
[data-xve-hidden] {
	display: none !important;
}
.xve-icon {
	flex: none;
}
.xve-icon-button {
	display: inline-flex;
	align-items: center;
	justify-content: center;
	min-width: 28px;
	height: 28px;
	padding: 0 6px;
	border: 0;
	border-radius: 4px;
	background: none;
	color: inherit;
	font: inherit;
	cursor: pointer;
}
.xve-icon-button:hover:not(:disabled),
.xve-icon-button[aria-pressed='true'] {
	background: var(--xl-soft);
}
.xve-icon-button:disabled {
	opacity: 0.4;
	cursor: default;
}

/* Workspace: formula bar, grid and sheet tabs between the ribbon and the status bar. */
.xve-workspace {
	position: relative;
	display: flex;
	flex: 1;
	min-height: 0;
	min-width: 0;
	flex-direction: column;
	background: var(--xve-sheet-bg, var(--office-paper));
}
.xve-formula-row {
	flex: none;
	min-width: 0;
	border-bottom: 1px solid var(--line);
	background: var(--surface);
}
.xve-grid-host {
	position: relative;
	display: flex;
	flex: 1;
	min-height: 0;
	min-width: 0;
	overflow: hidden;
	background: var(--xve-sheet-bg, var(--office-paper));
	color-scheme: light;
}
.xve-grid-host > * {
	flex: 1;
	min-width: 0;
}
.xve-tabs-row {
	flex: none;
	min-width: 0;
	border-top: 1px solid var(--line);
	background: var(--chrome);
}
.xve-comments-pane,
.xve-pivot-pane,
.xve-selection-pane,
.xve-a11y-pane {
	flex: none;
	width: 230px;
	max-width: 40%;
	overflow: auto;
	box-sizing: border-box;
	padding: 10px;
	border-left: 1px solid var(--line);
	background: var(--surface);
}
.xve-comments-pane,
.xve-a11y-pane {
	width: 300px;
}
.xve-a11y-pane header {
	display: flex;
	align-items: center;
	justify-content: space-between;
}
.xve-a11y-pane h2 {
	margin: 0;
	font-size: 14px;
}
.xve-a11y-pane h3 {
	margin: 12px 0 4px;
	font-size: 13px;
}
.xve-a11y-list {
	margin: 0;
	padding: 0;
	list-style: none;
}
.xve-a11y-list li {
	display: flex;
	flex-direction: column;
	align-items: stretch;
	gap: 2px;
	padding-block: 2px;
}
.xve-a11y-list li > button:first-child {
	text-align: start;
	font: inherit;
	color: inherit;
	background: transparent;
	border: 0;
	padding: 4px;
}
.xve-a11y-list li > button:first-child:hover {
	background: var(--xl-soft);
}
.xve-a11y-list li > button:not(:first-child) {
	align-self: flex-start;
	margin-inline-start: 4px;
}
.xve-pivot-pane {
	width: 280px;
	display: flex;
	flex-direction: column;
	gap: 6px;
}
.xve-pivot-pane[hidden] {
	display: none;
}
.xve-pivot-pane header {
	display: flex;
	align-items: center;
	justify-content: space-between;
}
.xve-pivot-pane h2 {
	margin: 0;
	font-size: 14px;
}
.xve-pivot-pane h3 {
	margin: 0 0 2px;
	font-size: 12px;
}
.xve-pivot-pane-note {
	margin: 0;
	padding: 4px 6px;
	border-left: 3px solid var(--line);
	font-size: 12px;
}
.xve-pivot-pane-fields {
	margin: 0;
	padding: 4px;
	max-height: 200px;
	overflow: auto;
	list-style: none;
	border: 1px solid var(--line);
}
.xve-pivot-pane-field label {
	display: flex;
	align-items: center;
	gap: 6px;
}
.xve-pivot-pane-areas {
	display: grid;
	grid-template-columns: 1fr 1fr;
	gap: 8px;
}
.xve-pivot-pane-area ul {
	margin: 0;
	padding: 2px;
	min-height: 48px;
	list-style: none;
	border: 1px solid var(--line);
}
.xve-pivot-pane-over {
	outline: 2px dashed var(--accent, currentColor);
}
.xve-pivot-pane-item {
	display: flex;
	align-items: center;
	justify-content: space-between;
	padding: 2px 4px;
	cursor: grab;
}
.xve-pivot-pane-item:focus-visible {
	outline: 2px solid var(--accent, currentColor);
	outline-offset: -2px;
}
.xve-pivot-pane-item-menu {
	cursor: pointer;
}
.xve-pivot-pane-footer {
	display: flex;
	align-items: center;
	justify-content: space-between;
	gap: 8px;
}
.xve-pivot-pane-live {
	position: absolute;
	width: 1px;
	height: 1px;
	overflow: hidden;
	clip-path: inset(50%);
	white-space: nowrap;
}
.xve-comments-pane header {
	display: flex;
	align-items: center;
	justify-content: space-between;
}
.xve-comments-pane h2 {
	margin: 0;
	font-size: 14px;
}
.xve-comments-new {
	margin-block: 8px;
}
.xve-selection-pane header {
	display: flex;
	align-items: center;
	justify-content: space-between;
	gap: 8px;
}
.xve-selection-pane h2 {
	margin: 0;
	font-size: 1em;
}
.xve-selection-pane ul {
	margin: 8px 0 0;
	padding: 0;
	list-style: none;
}
.xve-selection-pane li {
	display: flex;
	flex-wrap: wrap;
}
.xve-selection-pane li > ul {
	flex: 1 0 100%;
	margin: 0;
	padding-inline-start: 16px;
}
.xve-selection-pane li > button {
	flex: 1 1 0;
	min-width: 0;
	text-align: start;
	font: inherit;
	color: inherit;
	background: transparent;
	border: 0;
	padding: 6px;
}
.xve-selection-pane li > .xve-selection-visibility {
	flex: none;
	width: 32px;
	text-align: center;
}
.xve-selection-pane li > button:hover:not(:disabled),
.xve-selection-pane li > button[aria-pressed='true'] {
	background: var(--xl-soft);
}
.xve-empty {
	position: absolute;
	z-index: 5;
	inset: 0;
	display: grid;
	place-items: center;
	color: var(--muted);
	background: var(--chrome);
}
:host([show-formula-bar='false']) .xve-formula-row,
:host([show-toolbar='false']) .xve-ribbon {
	display: none;
}

/* Title bar: drawn by the shared office-ui-title-bar; the mark, background and borders come from its tokens. */
.xve-titlebar,
[part='quick-access-toolbar'] {
	display: block;
	flex: none;
	--office-title-bar-background: var(--chrome);
	--office-title-bar-foreground: var(--ink);
	--office-title-bar-border: var(--line);
	--office-title-bar-mark-background: var(--xl);
	--office-title-bar-mark-foreground: var(
		--xve-primary-foreground,
		var(--office-accent-foreground)
	);
}

/* Status bar: drawn by the shared office-ui-status-bar; this places it and styles the slotted stats. */
.xve-status {
	display: block;
	flex: none;
	min-width: 0;
	border-top: 1px solid var(--line);
}
.xve-status-stats {
	margin-inline-end: 10px;
	min-width: 0;
	overflow: hidden;
	color: var(--ink);
	font-size: 11px;
	text-overflow: ellipsis;
	white-space: nowrap;
}

/* Forced colours: selected, current and pressed states keep a system highlight. */
@media (forced-colors: active) {
	.xve-icon-button[aria-pressed='true'],
	.xve-selection-pane li > button[aria-pressed='true'] {
		forced-color-adjust: none;
		border-color: Highlight;
		background: Highlight;
		color: HighlightText;
	}
}
`;

// raw-css:src/xlsx/theme/ribbon.css?raw
var ribbon_default = `/* Ribbon: tabs, panels, groups and controls. Mirrors docx-viewer's styles/ribbon*.css. */
.xve-ribbon-gallery[data-office-gallery] .trigger {
	flex-direction: column;
	justify-content: flex-start;
	gap: 2px;
	height: 76px;
	padding: 3px 3px 2px;
	font-size: 11px;
	line-height: 1.15;
	white-space: normal;
	text-align: center;
}
.xve-ribbon-gallery[data-office-gallery] .trigger > svg {
	width: 28px;
	height: 28px;
}
.xve-ribbon-gallery[data-office-gallery] .trigger > span:not([aria-hidden]) {
	max-width: 56px;
}
.xve-ribbon-gallery[data-office-gallery] .trigger > span[aria-hidden] {
	line-height: 12px;
}
.ribbon-group[data-label='Illustrations'] :is(button.ribbon-large, .xve-ribbon-gallery .trigger) {
	min-width: 58px;
}
.ribbon-group[data-label='Illustrations'] button.ribbon-menu-button > .ribbon-icon:last-child {
	margin-top: 0;
}
.xve-ribbon {
	position: relative;
	display: flex;
	flex: none;
	min-width: 0;
	flex-direction: column;
	background: var(--surface);
	border-bottom: 1px solid var(--line);
}
/* The tab row, File button and collapse button are the shared office-ui-ribbon; these colour it. */
.xve-ribbon {
	--office-ribbon-contextual: var(--office-accent-ink);
}
.xve-ribbon::part(file) {
	font-weight: 600;
}
.ribbon-panel {
	display: flex;
	flex: none;
	box-sizing: border-box;
	height: 104px;
	min-width: 0;
	align-items: stretch;
	gap: 4px;
	padding: 6px 10px 4px;
	overflow-x: auto;
	overflow-y: hidden;
	scrollbar-width: thin;
}
.ribbon-group {
	position: relative;
	display: flex;
	flex: 0 0 auto;
	align-items: flex-start;
	min-width: 0;
	gap: 2px;
	padding: 2px 10px 18px 2px;
	border-right: 1px solid var(--line);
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
	white-space: nowrap;
	content: attr(data-caption);
}
.ribbon-caption-sizer {
	position: absolute;
	visibility: hidden;
	font-size: 10px;
	white-space: nowrap;
}
.ribbon-stack {
	display: flex;
	flex-direction: column;
	align-items: flex-start;
	gap: 2px;
}
.ribbon-stack > .ribbon-stack {
	flex-direction: row;
	align-items: center;
}
.ribbon-separator {
	align-self: stretch;
	width: 1px;
	margin: 2px 3px;
	background: var(--line);
}
.ribbon-stack > .ribbon-separator {
	width: auto;
	height: 1px;
}
.ribbon-stack > .ribbon-stack > .ribbon-separator {
	width: 1px;
	height: 20px;
}

/* Buttons */
.ribbon-group button {
	flex: none;
	min-width: 28px;
	height: 28px;
	max-width: 100%;
	padding: 0 4px;
	overflow: hidden;
	border: 1px solid transparent;
	border-radius: 4px;
	background: transparent;
	color: var(--ink);
	font: 400 var(--office-font-size-sm, 12px)/var(--office-line-height, 1.4)
		var(--xve-font, var(--office-font, system-ui, sans-serif));
	text-overflow: ellipsis;
	white-space: nowrap;
	cursor: pointer;
}
.ribbon-group button:hover:not(:disabled) {
	border-color: var(--line);
	background: var(--accent-soft);
}
.ribbon-group button[aria-pressed='true'],
.ribbon-group button[aria-expanded='true'] {
	border-color: color-mix(in srgb, var(--xl) 45%, transparent);
	background: color-mix(in srgb, var(--xl) 20%, transparent);
}
.ribbon-group button:active:not(:disabled) {
	background: color-mix(in srgb, var(--xl) 28%, transparent);
}
.ribbon-group button:focus-visible {
	outline: 2px solid var(--xl);
	outline-offset: -2px;
}
.ribbon-group button:disabled,
.ribbon-group input:disabled {
	opacity: 0.4;
	cursor: default;
}
.ribbon-group button.ribbon-small {
	display: inline-flex;
	align-items: center;
	justify-content: center;
	gap: 4px;
	height: 24px;
	padding: 0 3px;
}
.ribbon-group button.ribbon-small.ribbon-labelled {
	justify-content: flex-start;
	padding: 0 6px 0 4px;
}
.ribbon-group button.ribbon-large {
	display: flex;
	flex-direction: column;
	align-items: center;
	justify-content: flex-start;
	gap: 2px;
	width: auto;
	min-width: 48px;
	height: 76px;
	padding: 3px 3px 2px;
	font-size: 11px;
	line-height: 1.15;
	white-space: normal;
	text-align: center;
}
.ribbon-large > .ribbon-icon:last-child:not(:first-child) {
	margin-top: auto;
}
.ribbon-large > span,
.ribbon-caption {
	/* Two balanced lines (see ribbon/caption.ts); the button grows to the widest. */
	white-space: pre;
}
.ribbon-icon {
	flex: none;
}
.ribbon-icon[data-icon$='-caret'],
.ribbon-icon[data-icon='caret'] {
	opacity: 0.8;
}

/* Split buttons: a main half and a caret that opens a menu or the colour grid. */
.ribbon-split {
	display: inline-flex;
	align-items: stretch;
}
.ribbon-split.ribbon-split-large {
	flex-direction: column;
}
.ribbon-group .ribbon-split > button:first-child {
	border-top-right-radius: 0;
	border-bottom-right-radius: 0;
}
.ribbon-group .ribbon-split > .ribbon-caret {
	display: inline-flex;
	align-items: center;
	justify-content: center;
	padding: 0;
	border-top-left-radius: 0;
	border-bottom-left-radius: 0;
}
/* WCAG 2.5.8: the caret is a 24px target. Its face stays 14px wide, as in Excel; the 10px after
   it is a clear right border no state paints, so the hit area grows without the button looking
   any different. */
.ribbon-group .ribbon-split:not(.ribbon-split-large) > .ribbon-caret {
	/* As tall as its small main half, so a stack of splits keeps the 24px rows of the others. */
	height: 24px;
	width: 24px;
	min-width: 24px;
	border-right: 10px solid transparent;
	background-clip: padding-box;
}
.ribbon-group
	.ribbon-split:not(.ribbon-split-large)
	> .ribbon-caret:is(:hover, :active, [aria-expanded='true']) {
	border-right-color: transparent;
	background-clip: padding-box;
	box-shadow: inset -1px 0 var(--line);
}
/* The icon half and the caption half share the large button's 76px; the caption half holds two
   caption lines over the caret, as Excel's "Add Chart Element" does. */
.ribbon-group .ribbon-split-large > button:first-child {
	height: 37px;
	border-radius: 4px 4px 0 0;
}
.ribbon-group .ribbon-split-large > .ribbon-caret {
	width: auto;
	height: 39px;
	padding: 0 3px 1px;
	border-radius: 0 0 4px 4px;
	font-size: 11px;
	line-height: 1.15;
	flex-direction: column;
	justify-content: flex-start;
	gap: 0;
}
.ribbon-color {
	position: relative;
}
.ribbon-group button.ribbon-color::after {
	position: absolute;
	right: 4px;
	bottom: 2px;
	left: 4px;
	height: 3px;
	background: var(--bar, transparent);
	outline: 1px solid var(--line);
	content: '';
}

/* Editable combo boxes (font name and size) and plain selects. */
.ribbon-labelled-select {
	display: grid;
	grid-template-columns: 1fr 58px;
	align-items: center;
	gap: 4px;
	white-space: nowrap;
}

.ribbon-combo {
	display: inline-flex;
	align-items: stretch;
	height: 24px;
	border: 1px solid var(--control-line);
	border-radius: 3px;
	background: var(--surface);
}
.ribbon-combo:focus-within {
	border-color: var(--xl);
	outline: 1px solid var(--xl);
}
.ribbon-combo input {
	flex: 1;
	min-width: 0;
	padding: 0 6px;
	border: 0;
	background: transparent;
	color: var(--ink);
	font: var(--office-font-size-sm, 12px)/var(--office-line-height, 1.4)
		var(--xve-font, var(--office-font, system-ui, sans-serif));
	outline: none;
}
.ribbon-group .ribbon-combo .ribbon-caret {
	width: 18px;
	min-width: 18px;
	height: 100%;
	padding: 0;
	border: 0;
	border-radius: 0;
}

/* Plain drop-downs (Number Format) and gallery previews. */
.ribbon-group select.ribbon-select {
	height: 24px;
	padding: 0 6px;
	border: 1px solid var(--control-line);
	border-radius: 3px;
	background: var(--surface);
	color: var(--ink);
	font: var(--office-font-size-sm, 12px)/var(--office-line-height, 1.4)
		var(--xve-font, var(--office-font, system-ui, sans-serif));
	text-overflow: ellipsis;
}
.ribbon-group select.ribbon-select:focus-visible {
	outline: 2px solid var(--xl);
	outline-offset: -1px;
}
.ribbon-gallery-preview {
	display: block;
	height: 36px;
	margin-bottom: 3px;
	border: 1px solid var(--line);
	border-radius: 2px;
	background: #fff;
	color: #1f1f1f;
	font-size: 11px;
	line-height: 36px;
	text-align: center;
	overflow: hidden;
	white-space: nowrap;
	text-overflow: ellipsis;
}
.ribbon-gallery-preview > svg {
	display: block;
	width: 100%;
	height: 100%;
}

/* Dialog launcher: the corner arrow of a group. */
.ribbon-group button.ribbon-launcher {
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

/* Collapsed groups: a narrow ribbon folds its rightmost groups into one dropdown each. An
   unfolded group keeps its button, hidden by a rule that must outrank \`button.ribbon-large\`. */
.ribbon-group:not([data-collapsed]) > .ribbon-overflow-button {
	display: none;
}
.ribbon-group[data-collapsed] {
	padding-right: 4px;
}
.ribbon-group[data-collapsed] > :not(.ribbon-overflow-button) {
	display: none !important;
}
.ribbon-group[data-collapsed] > button.ribbon-overflow-button {
	display: flex;
}
.ribbon-group[data-collapsed]::after {
	display: none;
}
.ribbon-overflow-panel .ribbon-group {
	min-height: 84px;
	padding-right: 2px;
	border: 0;
}

/* KeyTips */
.xve-keytip {
	position: absolute;
	bottom: -2px;
	left: 50%;
	z-index: 70;
	min-width: 16px;
	padding: 1px 4px;
	border: 1px solid var(--line);
	border-radius: 3px;
	background: var(--office-keytip-background, #fff);
	color: var(--office-keytip-foreground, #1f1f1f);
	font: 600 var(--office-font-size-xs, 11px)/var(--office-line-height, 1.4)
		var(--xve-font, var(--office-font, system-ui, sans-serif));
	text-align: center;
	pointer-events: none;
	transform: translateX(-50%);
}
.xve-keytip-command {
	position: fixed;
	bottom: auto;
}

/* Command icon accents inherit the common semantic palette. */
:host {
	--ribbon-accent-blue: var(--office-info, #2b7cd3);
	--ribbon-accent-green: var(--office-accent, #2f9e5f);
	--ribbon-accent-red: var(--office-danger, #d13438);
	--ribbon-accent-orange: var(--office-warning, #d9822b);
}
.ribbon-icon[data-accent='blue'] {
	color: var(--ribbon-accent-blue);
}
.ribbon-icon[data-accent='green'] {
	color: var(--ribbon-accent-green);
}
.ribbon-icon[data-accent='red'] {
	color: var(--ribbon-accent-red);
}
.ribbon-icon[data-accent='orange'] {
	color: var(--ribbon-accent-orange);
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

// raw-css:src/xlsx/theme/ribbon-parity.css?raw
var ribbon_parity_default = `.xve-cell-styles[mode='inline'] .strip {
	display: grid;
	grid-template-columns: repeat(2, 106px);
	grid-template-rows: repeat(2, 30px);
	padding: 2px;
}
.xve-cell-styles[mode='inline'] .trigger {
	min-width: 18px;
	width: 18px;
	max-width: 18px;
	height: 66px;
	padding: 0;
}
.xve-cell-styles[mode='inline'] .trigger > span:not([aria-hidden]),
.xve-cell-styles[mode='inline'] .trigger > svg {
	display: none;
}
`;

// raw-css:src/xlsx/theme/popups.css?raw
var popups_default = `/* Floating surfaces: ribbon popovers, menus, the colour grid, Tell me, toasts and the shell dialogs. */
.ribbon-popover {
	position: fixed;
	z-index: 1000;
	box-sizing: border-box;
	padding: 4px;
	border: 1px solid var(--line);
	border-radius: 6px;
	background: var(--xve-popover, var(--office-popover));
	box-shadow: 0 6px 20px rgb(0 0 0 / 0.18);
	color: var(--xve-popover-foreground, var(--office-popover-foreground));
	font: var(--office-font-size-sm, 12px)/var(--office-line-height, 1.4)
		var(--xve-font, var(--office-font, system-ui, sans-serif));
}
/* In the top layer (ribbon/top-layer.ts) the UA's popover rules would centre and restyle it;
   :where keeps this no stronger than the base rule so the variants below still win. */
.ribbon-popover:where([popover]) {
	inset: auto;
	margin: 0;
	overflow: visible;
}
.ribbon-popover.ribbon-menu-list,
.ribbon-popover.ribbon-list {
	display: flex;
	min-width: 180px;
	max-height: min(70vh, 420px);
	flex-direction: column;
	overflow-y: auto;
}
.ribbon-menu-list [role='menuitem'],
.ribbon-menu-list [role='menuitemcheckbox'],
.ribbon-list [role='option'] {
	display: flex;
	align-items: center;
	gap: 10px;
	width: 100%;
	padding: 5px 12px 5px 8px;
	border: 0;
	border-radius: 3px;
	background: none;
	color: inherit;
	font: inherit;
	text-align: left;
	white-space: nowrap;
	cursor: pointer;
}
.ribbon-menu-list [role^='menuitem']:hover:not(:disabled),
.ribbon-menu-list [role^='menuitem']:focus-visible,
.ribbon-list [role='option']:hover,
.ribbon-list [role='option']:focus-visible {
	background: var(--accent-soft);
	outline: none;
}
.ribbon-menu-list [role^='menuitem']:disabled {
	opacity: 0.45;
	cursor: default;
}
.ribbon-menu-list [aria-checked='true'] {
	font-weight: 600;
}
.ribbon-menu-list .ribbon-menu-icon {
	display: inline-flex;
	width: 16px;
}
.ribbon-menu-list .ribbon-menu-shortcut {
	margin-left: auto;
	padding-left: 18px;
	color: var(--muted);
}
.ribbon-menu-list [role='separator'] {
	height: 1px;
	margin: 4px 2px;
	background: var(--line);
}
.ribbon-list [aria-selected='true'] {
	color: var(--xl);
	font-weight: 600;
}
.ribbon-popover.ribbon-gallery-menu {
	display: grid;
	grid-template-columns: repeat(var(--gallery-columns, 4), 96px);
	gap: 4px;
	max-height: min(70vh, 420px);
	overflow-y: auto;
}
.ribbon-popover.ribbon-gallery-compact {
	grid-template-columns: repeat(var(--gallery-columns), minmax(56px, 72px));
}
.ribbon-gallery-section {
	display: contents;
}
.ribbon-gallery-heading {
	grid-column: 1 / -1;
	font-weight: 600;
	padding: 4px;
}
.ribbon-gallery-menu button {
	padding: 4px;
	border: 1px solid transparent;
	border-radius: 3px;
	background: none;
	color: inherit;
	font: inherit;
	cursor: pointer;
}
.ribbon-gallery-menu button:hover,
.ribbon-gallery-menu button:focus-visible {
	border-color: var(--line);
	background: var(--accent-soft);
	outline: none;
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

/* Toasts */
.xve-toasts {
	position: absolute;
	z-index: 90;
	right: 16px;
	bottom: 40px;
	display: flex;
	max-width: min(420px, calc(100% - 32px));
	flex-direction: column;
	gap: 8px;
	pointer-events: none;
}
.xve-toast {
	display: flex;
	align-items: flex-start;
	gap: 8px;
	padding: 10px 12px;
	border: 1px solid var(--line);
	border-left: 4px solid var(--xl);
	border-radius: 6px;
	background: var(--xve-popover, var(--office-popover));
	box-shadow: 0 8px 24px #0003;
	color: var(--xve-popover-foreground, var(--office-popover-foreground));
	pointer-events: auto;
}
.xve-toast[data-kind='warning'] {
	border-left-color: #b7791f;
}
.xve-toast[data-kind='error'] {
	border-left-color: var(--xve-destructive, var(--office-danger));
}
.xve-toast-text {
	flex: 1;
}

/* Shell dialogs (shortcut help, prompts) */
.xve-dialog {
	position: absolute;
	z-index: 85;
	top: 120px;
	left: 50%;
	display: grid;
	box-sizing: border-box;
	width: min(440px, calc(100% - 32px));
	gap: 10px;
	padding: 18px 20px;
	border: 1px solid var(--line);
	border-radius: 8px;
	background: var(--xve-popover, var(--office-popover));
	box-shadow: 0 12px 32px #0003;
	color: var(--ink);
	transform: translateX(-50%);
}
.xve-dialog h2 {
	margin: 0 0 4px;
	font-size: 16px;
	font-weight: 600;
}
.xve-dialog-actions {
	display: flex;
	justify-content: flex-end;
	gap: 8px;
	margin-top: 6px;
}
.xve-dialog-actions button {
	min-height: 30px;
	padding: 0 14px;
	border: 1px solid var(--line);
	border-radius: 4px;
	background: var(--surface);
	color: var(--ink);
	font: inherit;
	cursor: pointer;
}
.xve-dialog-actions .xve-dialog-primary {
	border-color: var(--xl);
	background: var(--xl);
	color: var(--xve-primary-foreground, var(--office-accent-foreground));
}
.xve-shortcut-help {
	width: min(620px, calc(100% - 32px));
	max-height: calc(100% - 160px);
	overflow: auto;
}
.xve-shortcut-help p {
	margin: 0;
	color: var(--muted);
	font-size: 12px;
}
.xve-shortcut-help table {
	width: 100%;
	border-collapse: collapse;
}
.xve-shortcut-help th,
.xve-shortcut-help td {
	padding: 5px 8px;
	border-bottom: 1px solid var(--line);
	text-align: left;
	vertical-align: top;
}
.xve-shortcut-help th {
	color: var(--muted);
	font-size: 12px;
	font-weight: 600;
}
.xve-shortcut-help kbd {
	padding: 1px 6px;
	border: 1px solid var(--line);
	border-radius: 4px;
	background: var(--surface);
	font:
		12px/1.4 ui-monospace,
		Consolas,
		monospace;
	white-space: nowrap;
}

/* Forced colours: selected, current and pressed states keep a system highlight. */
@media (forced-colors: active) {
	.ribbon-list [aria-selected='true'] {
		forced-color-adjust: none;
		border-color: Highlight;
		background: Highlight;
		color: HighlightText;
	}
}
`;

// raw-css:src/xlsx/theme/backstage.css?raw
var backstage_default = `/* File backstage: the shared office-ui-backstage draws the navigation; these style the page content.
   The nav colours come from its tokens. */
.xve-backstage {
	z-index: 40;
	--office-background: var(--surface);
	--office-backstage-nav-width: 220px;
	--office-backstage-nav-background: var(--xl);
	--office-backstage-item-hover: var(--xl-strong);
	--office-backstage-nav-foreground: var(--xve-primary-foreground, var(--office-accent-foreground));
}
.xve-backstage-content {
	overflow: auto;
	padding: 28px 40px;
	color: var(--ink);
}
.xve-backstage-content h2 {
	margin: 0 0 20px;
	font-size: 30px;
	font-weight: 300;
}
.xve-backstage-content h3 {
	margin: 24px 0 10px;
	font-size: 15px;
	font-weight: 600;
}
.xve-backstage-content .xve-backstage-title {
	margin: 0 0 4px;
	/* Narrow windows shrink the name before it has to break, and then only between words. */
	font-size: clamp(18px, 2.2vw, 26px);
	font-weight: 400;
	overflow-wrap: break-word;
}
.xve-backstage-muted {
	color: var(--muted);
}
.xve-backstage-facts {
	display: grid;
	grid-template-columns: max-content minmax(0, 1fr);
	gap: 6px 24px;
	margin: 0;
}
.xve-backstage-facts dt {
	color: var(--muted);
}
.xve-backstage-facts dd {
	margin: 0;
	overflow-wrap: anywhere;
}
.xve-compatibility-notes {
	display: grid;
	gap: 8px;
	max-width: 760px;
	margin: 0;
	padding: 0;
	list-style: none;
}
.xve-compatibility-notes li {
	display: flex;
	gap: 8px;
	padding: 10px 12px;
	border: 1px solid var(--line);
	border-radius: 6px;
	line-height: 1.45;
}
.xve-compatibility-notes .xve-icon {
	margin-top: 2px;
	color: #b7791f;
}
.xve-backstage-columns {
	display: grid;
	grid-template-columns: minmax(0, 1fr) 300px;
	gap: 40px;
	align-items: start;
}
.xve-backstage-properties {
	padding: 4px 0 0 24px;
	border-left: 1px solid var(--line);
}
.xve-backstage-properties h3 {
	margin-top: 0;
}
.xve-backstage-tiles {
	display: flex;
	flex-wrap: wrap;
	gap: 12px;
}
.xve-backstage-tile {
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
.xve-backstage-tile:hover {
	border-color: var(--line);
	background: var(--xl-soft);
}
.xve-backstage-tile-preview {
	display: block;
	width: 150px;
	height: 112px;
	border: 1px solid var(--line);
	background-color: #fff;
	background-image:
		linear-gradient(#e1e1e1 1px, transparent 1px),
		linear-gradient(90deg, #e1e1e1 1px, transparent 1px);
	background-size: 30px 14px;
	box-shadow: 0 1px 3px #0002;
}
.xve-backstage-tile-preview[data-template]::before {
	display: block;
	height: 14px;
	background: var(--xl);
	content: '';
	opacity: 0.85;
}
.xve-backstage-card {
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
.xve-backstage-card h3 {
	margin: 0 0 4px;
}
.xve-backstage-card p {
	margin: 0;
}
.xve-backstage-actions {
	display: flex;
	flex-wrap: wrap;
	justify-content: flex-end;
	gap: 8px;
}
.xve-backstage-primary:disabled {
	opacity: 0.55;
	cursor: default;
}
.xve-backstage-link {
	padding: 0;
	border: 0;
	background: none;
	color: var(--xl);
	font: inherit;
	cursor: pointer;
	margin: 6px 0 18px;
	text-decoration: underline;
	text-underline-offset: 2px;
}
.xve-backstage-link:hover {
	color: var(--xl-strong);
}
.xve-backstage-primary {
	padding: 8px 18px;
	border: 0;
	border-radius: 4px;
	background: var(--xl);
	color: var(--xve-primary-foreground, var(--office-accent-foreground));
	font: inherit;
	cursor: pointer;
	white-space: nowrap;
}
.xve-backstage-field {
	display: grid;
	gap: 4px;
	max-width: 420px;
	margin-bottom: 14px;
	color: var(--muted);
	font-size: 12px;
}
.xve-backstage-field input,
.xve-backstage-field select {
	height: 32px;
	padding: 0 8px;
	border: 1px solid var(--line);
	border-radius: 4px;
	background: var(--surface);
	color: var(--ink);
	font: var(--office-font-size-md, 14px)/var(--office-line-height, 1.4)
		var(--xve-font, var(--office-font, system-ui, sans-serif));
}
/* File > Options > Customize Ribbon, shown in the shared Options dialog. */
.xve-options-note {
	margin: 0 0 8px;
	color: var(--muted);
	font-size: 11px;
}
.xve-options-action {
	margin: 0 0 8px;
	padding: 6px 11px;
	border: 1px solid var(--line);
	border-radius: 4px;
	background: transparent;
	color: inherit;
	font: inherit;
	font-size: 12px;
	cursor: pointer;
}
.xve-options h3 {
	margin: 14px 0 4px;
	padding-bottom: 2px;
	border-bottom: 1px solid var(--line);
	color: var(--muted);
	font-size: 10px;
	font-weight: 700;
	letter-spacing: 0.04em;
	text-transform: uppercase;
}
.xve-customize-group {
	margin: 0 0 8px;
	padding: 6px 10px 8px;
	border: 1px solid var(--line);
	border-radius: 4px;
}
.xve-customize-group legend {
	padding: 0 4px;
	color: var(--muted);
	font-size: 11px;
}
.xve-customize-row {
	display: inline-flex;
	align-items: center;
	gap: 6px;
	min-width: 180px;
	padding: 2px 8px 2px 0;
	font-size: 12px;
}
/* File > Options > Advanced > Edit Custom Lists. */
.xve-custom-lists {
	display: grid;
	grid-template-columns: 1fr 1fr auto;
	gap: 10px;
	align-items: start;
	margin-bottom: 10px;
}
.xve-custom-lists-col {
	display: flex;
	flex-direction: column;
	gap: 4px;
	font-size: 12px;
}
.xve-custom-lists-select,
.xve-custom-lists-entries,
.xve-custom-lists-range {
	border: 1px solid var(--line);
	border-radius: 4px;
	padding: 4px 6px;
	background: var(--surface);
	color: var(--ink);
	font: inherit;
	font-size: 12px;
}
.xve-custom-lists-actions {
	display: flex;
	flex-direction: column;
	padding-top: 20px;
}
.xve-custom-lists-import {
	display: flex;
	align-items: center;
	gap: 8px;
	font-size: 12px;
}
.xve-custom-lists-import .xve-options-action {
	margin: 0;
}
@media (max-width: 760px) {
	.xve-backstage-content {
		padding: 20px;
	}
	.xve-backstage-columns {
		grid-template-columns: minmax(0, 1fr);
	}
	.xve-backstage-properties {
		padding-left: 0;
		border-left: 0;
	}
}
`;

// raw-css:src/xlsx/theme/chart-series.css?raw
var chart_series_default = `.xve-canvas-row {
	display: flex;
	flex: 1;
	min-width: 0;
	min-height: 0;
}
.xve-chart-series-pane {
	box-sizing: border-box;
	width: 300px;
	max-width: 45%;
	flex: none;
	overflow: auto;
	border-left: 1px solid var(--line);
	background: var(--surface);
}
.xve-chart-series-pane .xve-field {
	display: grid;
	grid-template-columns: 1fr 70px 12px;
	align-items: center;
	gap: 6px;
	margin: 14px 0;
}
.xve-chart-series-pane .xve-input-number {
	box-sizing: border-box;
	width: 70px;
	min-width: 0;
}
.xve-chart-series-range .office-range-control {
	box-sizing: border-box;
	width: 100%;
	margin: 0 0 8px;
}
.xve-chart-series-fill .xve-field:first-of-type {
	margin-top: 0;
}
.xve-chart-series-pane .xve-field:has(select),
.xve-chart-series-pane .xve-field:has(.xve-chart-series-color),
.xve-chart-series-pane .xve-field:has(office-ui-gallery) {
	grid-template-columns: 1fr minmax(100px, 1fr);
}
.xve-chart-series-pane office-ui-gallery .trigger {
	box-sizing: border-box;
	width: 100%;
	white-space: normal;
}
.xve-chart-series-color {
	height: 28px;
	background: var(--series-fill);
	border: 1px solid var(--line);
	cursor: pointer;
}
.xve-chart-series-color:disabled {
	opacity: 0.5;
	cursor: default;
}
.xve-chart-series-gradient {
	margin-top: 18px;
}
.xve-chart-gradient-buttons {
	display: flex;
	gap: 8px;
	justify-content: flex-end;
}
.xve-chart-gradient-selector {
	display: flex;
	align-items: center;
	gap: 8px;
}
.xve-chart-gradient-selector .office-gradient-stop-track {
	flex: 1;
	min-width: 0;
}
.xve-chart-gradient-buttons .xve-button {
	width: 26px;
	height: 28px;
	padding: 0;
	font-size: 18px;
}
/* The shared SmartArt text pane, beside the grid while a SmartArt graphic is selected. */
.xve-smartart-text-pane {
	box-sizing: border-box;
	flex: none;
	align-self: flex-start;
	width: 260px;
	max-width: 40%;
	margin: 8px;
}
.xve-smartart-text-pane[hidden] {
	display: none;
}
.xve-cmd-dialog .xve-smartart-picker {
	display: grid;
	width: min(760px, 86vw);
}
`;

// src/xlsx/theme/styles.ts
var themeTokenText = ":host{color-scheme:var(--office-color-scheme, light);}" + legacyThemeAliases(":host", "--xve-", "--xlsx-theme-"), editorStyleText = withTokens(
  [
    themeTokenText,
    legacyThemeBridge(".xve-frame", "--xlsx-theme-"),
    shell_default,
    ribbon_default,
    ribbon_parity_default,
    popups_default,
    backstage_default,
    chart_series_default,
    range_control_default
  ].join(`
`)
);

// src/xlsx/editor-attributes.ts
var XLSX_EDITOR_ATTRIBUTES = [
  "locale",
  "read-only",
  "file-name",
  "author-name",
  "theme",
  "show-toolbar",
  "show-formula-bar"
], DEFAULT_FILE_NAME = "Book1.xlsx", DEFAULT_AUTHOR_NAME = "Author";
function isXlsxEditorAttribute(name) {
  return XLSX_EDITOR_ATTRIBUTES.includes(name);
}
function applyAttribute(target52, name, value) {
  switch (name) {
    case "locale":
      normalizeEditorLocale(value ?? "en") !== target52.locale && (target52.locale = value ?? "en");
      return;
    case "read-only":
      target52.readOnly = value !== null && value !== "false";
      return;
    case "file-name": {
      let next = value || DEFAULT_FILE_NAME;
      next !== target52.fileName && (target52.fileName = next);
      return;
    }
    case "author-name": {
      let next = value || DEFAULT_AUTHOR_NAME;
      next !== target52.authorName && (target52.authorName = next);
      return;
    }
    case "theme": {
      let next = normalizeThemeMode(value);
      next !== target52.theme && (target52.theme = next);
      return;
    }
    case "show-toolbar":
      value !== "false" !== target52.showToolbar && (target52.showToolbar = value !== "false");
      return;
    case "show-formula-bar":
      value !== "false" !== target52.showFormulaBar && (target52.showFormulaBar = value !== "false");
  }
}
function reflectAttribute(element, name, value) {
  if (typeof element.setAttribute != "function") return;
  if ((name === "show-toolbar" || name === "show-formula-bar") && typeof value == "boolean") {
    element.getAttribute(name) !== (value ? null : "false") && (value ? element.removeAttribute(name) : element.setAttribute(name, "false"));
    return;
  }
  if (typeof value == "boolean") {
    element.hasAttribute(name) !== value && element.toggleAttribute(name, value);
    return;
  }
  let current = element.getAttribute(name);
  current !== value && (name === "locale" && current !== null && normalizeEditorLocale(current) === value || element.setAttribute(name, value));
}

// src/xlsx/add-in-mount.ts
function watchExcelAddIns(ctx) {
  return watchOfficeAddIns(
    ctx.root,
    (label) => ctx.t(label),
    "excel",
    () => ctx.locale(),
    () => excelAddInSelection(ctx),
    syncInstalledRibbonTabs
  );
}

// src/xlsx/backstage/parts.ts
function heading(page, text3, level = "h2") {
  let node = page.doc.createElement(level);
  return node.textContent = text3, node;
}
function paragraph(page, text3, className = "") {
  let node = page.doc.createElement("p");
  return node.textContent = text3, className && (node.className = className), node;
}
function primary(page, label, run) {
  let button5 = page.doc.createElement("button");
  return button5.type = "button", button5.className = "xve-backstage-primary", button5.textContent = label, button5.addEventListener("click", run), button5;
}
function labelled(page, label, control) {
  let wrap = page.doc.createElement("label");
  wrap.className = "xve-backstage-field";
  let text3 = page.doc.createElement("span");
  return text3.textContent = label, control.setAttribute("aria-label", label), wrap.append(text3, control), wrap;
}
function card(page, title, description, action) {
  let node = page.doc.createElement("div");
  node.className = "xve-backstage-card";
  let text3 = page.doc.createElement("div");
  return text3.append(heading(page, title, "h3"), paragraph(page, description, "xve-backstage-muted")), node.append(text3, action), node;
}
function facts(page, rows) {
  let list = page.doc.createElement("dl");
  list.className = "xve-backstage-facts";
  for (let [label, value] of rows) {
    let term = page.doc.createElement("dt");
    term.textContent = page.t(label);
    let detail = page.doc.createElement("dd");
    detail.textContent = value, list.append(term, detail);
  }
  return list;
}
function noteList(page, notes, empty) {
  let list = page.doc.createElement("ul");
  list.className = "xve-compatibility-notes";
  for (let note of notes) {
    let item = page.doc.createElement("li"), text3 = page.doc.createElement("span");
    text3.textContent = note, item.append(ribbonIcon(page.doc, "warning", 16), text3), item.querySelector("svg")?.classList.add("xve-icon"), list.append(item);
  }
  if (!notes.length) {
    let item = page.doc.createElement("li");
    item.textContent = empty, list.append(item);
  }
  return list;
}
var runFile = (page, command, fileName) => () => {
  page.host.close(), page.host.fileCommand(command, fileName);
};

// src/xlsx/backstage/properties-custom.ts
function customProperties(page, workbook) {
  let { doc, host, t } = page, section = doc.createElement("section"), render = () => {
    section.replaceChildren(heading(page, t("Custom properties"), "h3"));
    let properties2 = workbook.properties.custom ?? [];
    for (let [index, property] of properties2.entries()) {
      let input = doc.createElement("input");
      input.type = property.type === "bool" ? "checkbox" : property.type === "i4" || property.type === "r8" ? "number" : "text", input.disabled = host.ctx.readOnly() || property.type === "raw", property.type === "bool" ? input.checked = property.value : input.value = property.type === "raw" ? property.xml : String(property.value), input.addEventListener("change", () => {
        if (host.ctx.readOnly() || property.type === "raw" || host.ctx.workbook() !== workbook)
          return;
        let updated = property;
        if (property.type === "bool") updated = { ...property, value: input.checked };
        else if (property.type === "i4" || property.type === "r8") {
          let value2 = Number(input.value);
          if (!input.value.trim() || !Number.isFinite(value2) || property.type === "i4" && (!Number.isInteger(value2) || value2 < -2147483648 || value2 > 2147483647)) {
            input.value = String(property.value);
            return;
          }
          updated = { ...property, value: value2 };
        } else if (property.type === "lpwstr" || property.type === "filetime") {
          if (property.type === "filetime" && !Number.isFinite(Date.parse(input.value))) {
            input.value = property.value;
            return;
          }
          updated = { ...property, value: input.value };
        }
        host.setProperty(
          "custom",
          (workbook.properties.custom ?? []).map((p, i) => i === index ? updated : p)
        );
      });
      let remove = primary(page, t("Remove"), () => {
        host.ctx.readOnly() || host.ctx.workbook() !== workbook || (host.setProperty(
          "custom",
          (workbook.properties.custom ?? []).filter((_, i) => i !== index)
        ), render());
      });
      remove.disabled = host.ctx.readOnly(), section.append(labelled(page, property.name, input), remove);
    }
    let name = doc.createElement("input"), value = doc.createElement("input");
    name.disabled = value.disabled = host.ctx.readOnly();
    let add = primary(page, t("Add text property"), () => {
      if (host.ctx.readOnly() || host.ctx.workbook() !== workbook) return;
      let key = name.value.trim(), current = workbook.properties.custom ?? [];
      !key || current.some((p) => p.name.toLowerCase() === key.toLowerCase()) || (host.setProperty("custom", [...current, { name: key, type: "lpwstr", value: value.value }]), render());
    });
    add.disabled = host.ctx.readOnly(), section.append(
      labelled(page, t("Property name"), name),
      labelled(page, t("Property value"), value),
      add
    );
  };
  return render(), section;
}

// src/xlsx/backstage/pages-info.ts
function formatNotes(workbook, t) {
  let format2 = openedFormat(workbook);
  return format2 === "xls" && workbook.legacyAddin ? [
    t(
      "Save converts this add-in to an .xlam copy. Keep the original .xla file for features that cannot be converted."
    )
  ] : format2 === "xls" ? [
    workbook.vba?.trusted ? t(
      "Save creates an .xlsm copy with the VBA project. Keep the original Excel 97-2003 file for features that cannot be converted."
    ) : t(
      "Save converts this Excel 97-2003 file to .xlsx. Keep the original for features that cannot be converted."
    )
  ] : format2 === "xlsb" ? [
    workbook.vba?.trusted ? t(
      "Save creates a macro-enabled workbook (.xlsm) with the VBA project and leaves the original .xlsb unchanged."
    ) : t(
      "This workbook was opened from an Excel Binary Workbook (.xlsb). Save writes an Excel Workbook (.xlsx); the original .xlsb file is not changed."
    )
  ] : format2 === "csv" ? [
    t(
      "This workbook was opened from a CSV file, which keeps values only. Save writes an Excel Workbook (.xlsx); use Export to write CSV."
    )
  ] : [];
}
function contentNotes(workbook, t) {
  let notes = [], sheets = workbook.sheets;
  return sheets.some((sheet) => sheet.drawings.some((d) => d.kind === "formControl" && d.activeX)) && notes.push(
    t(
      "ActiveX controls are drawn from their saved picture and kept in the file, but they do not run in this editor."
    )
  ), sheets.some((sheet) => sheet.namedSheetViews?.length) && notes.push(t("Use Sheet View on the View tab to switch between saved filters.")), notes;
}
function compatibilityNotes(workbook, t) {
  return [...formatNotes(workbook, t), ...contentNotes(workbook, t), ...workbook.warnings];
}
var PROPERTY_FIELDS = [
  ["title", "Title"],
  ["subject", "Subject"],
  ["creator", "Author"],
  ["keywords", "Tags"],
  ["description", "Comments"]
], MORE_PROPERTY_FIELDS = [
  ["category", "Category"],
  ["contentStatus", "Content status"],
  ["company", "Company"],
  ["manager", "Manager"],
  ["hyperlinkBase", "Hyperlink base"]
], FORMAT_NAMES = {
  xlsx: "Excel Workbook (.xlsx)",
  xlsm: "Excel Macro-Enabled Workbook (.xlsm)",
  xltx: "Excel Template (.xltx)",
  xltm: "Excel Macro-Enabled Template (.xltm)",
  xlam: "Excel Add-In (.xlam)",
  xls: "Excel 97-2003 Workbook (.xls)",
  xlsb: "Excel Binary Workbook (.xlsb)",
  csv: "CSV (Comma delimited)",
  ods: "OpenDocument Spreadsheet (.ods)",
  new: "New workbook"
};
function countCells(workbook) {
  let cells = 0, formulas = 0;
  for (let sheet of workbook.sheets)
    for (let row2 of sheet.rows.values())
      for (let cell of row2.values())
        cells++, cell.formula && formulas++;
  return { cells, formulas };
}
function propertyInputs(page, workbook, fields) {
  let { doc, host, t } = page, list = doc.createElement("div");
  list.className = "xve-backstage-property-fields";
  for (let [key, label] of fields) {
    let input = doc.createElement("input");
    input.type = "text", input.value = workbook.properties[key] ?? "", input.readOnly = host.ctx.readOnly(), input.addEventListener("change", () => host.setProperty(key, input.value)), list.append(labelled(page, t(label), input));
  }
  return list;
}
function properties(page, workbook) {
  let { doc, t } = page, more = doc.createElement("div");
  more.className = "xve-backstage-more-properties", more.id = "xve-backstage-more-properties", more.hidden = true, more.append(
    propertyInputs(page, workbook, MORE_PROPERTY_FIELDS),
    customProperties(page, workbook)
  );
  let toggle2 = doc.createElement("button");
  toggle2.type = "button", toggle2.className = "xve-backstage-link", toggle2.setAttribute("aria-controls", more.id);
  let sync = () => {
    toggle2.textContent = t(more.hidden ? "Show all properties" : "Show fewer properties"), toggle2.setAttribute("aria-expanded", String(!more.hidden));
  };
  return toggle2.addEventListener("click", () => {
    more.hidden = !more.hidden, sync();
  }), sync(), [propertyInputs(page, workbook, PROPERTY_FIELDS), more, toggle2];
}
var ENCRYPT_COMMAND = "file.encrypt";
function protectCard(page) {
  let { doc, host, t } = page;
  if (!host.setPassword || host.ctx.readOnly() || host.isHidden?.(ENCRYPT_COMMAND)) return null;
  let protectedSave = host.passwordProtected?.() ?? false, actions = doc.createElement("div");
  actions.className = "xve-backstage-actions";
  let encrypt = primary(
    page,
    t(protectedSave ? "Change password" : "Encrypt Workbook"),
    () => {
      host.setPassword?.();
    }
  );
  return actions.append(encrypt), protectedSave && actions.append(primary(page, t("Remove password"), () => host.removePassword?.())), card(
    page,
    t("Protect Workbook"),
    t(
      protectedSave ? "Excel saves are encrypted with the password set for this workbook. CSV exports are not encrypted." : "Saving writes this workbook without a password. Set a password here to encrypt Excel saves."
    ),
    actions
  );
}
function worksheetRecovery(page, workbook) {
  let { host, t } = page, { ctx } = host, modules = recoverableWorksheetModules(workbook);
  if (!modules.length) return;
  let session = ctx.session(), editable = () => session?.recoverWorksheetModules && ctx.session() === session && ctx.workbook() === workbook && !ctx.readOnly() && !workbook.structureLocked && !ctx.isCollaborating?.() && !ctx.collaborationActive?.(), restore = primary(page, t("Attach to blank sheets"), () => {
    if (!editable() || !session?.recoverWorksheetModules) return;
    let current = recoverableWorksheetModules(workbook);
    if (current.length !== modules.length || current.some((item, i) => item.id !== modules[i]?.id)) {
      renderInfo(page);
      return;
    }
    try {
      let index = session.recoverWorksheetModules();
      if (ctx.session() !== session) return;
      ctx.setActiveSheet(index), host.close();
    } catch (error) {
      ctx.toast(t(error instanceof Error ? error.message : String(error)), "warning");
    }
  });
  restore.disabled = !editable();
  let message = t(
    "Use Undo to restore deleted sheets and their data. Attaching VBA to blank sheets recovers only the code."
  );
  return card(
    page,
    t("Recover worksheet VBA"),
    `${message} (${modules.map((m) => m.name).join(", ")})`,
    restore
  );
}
function renderInfo(page) {
  let { host, t, doc, content } = page, workbook = host.ctx.workbook(), state = host.saveState(), status = state === "dirty" ? "Unsaved changes" : state === "saved-local" ? "Saved to this device" : "Saved", title = heading(page, host.fileName());
  title.classList.add("xve-backstage-title");
  let left = doc.createElement("div");
  left.append(
    title,
    paragraph(page, t(status), "xve-backstage-muted"),
    ...signaturePanel(doc, workbook?.signatures, host.ctx.locale())
  );
  let protect = workbook ? protectCard(page) : null;
  protect && left.append(protect);
  let recovery = workbook && worksheetRecovery(page, workbook);
  recovery && left.append(recovery), left.append(
    heading(page, t("Inspect Workbook"), "h3"),
    paragraph(page, t("Compatibility notes"), "xve-backstage-muted"),
    noteList(
      page,
      workbook ? compatibilityNotes(workbook, t) : [],
      t("No compatibility notes for this workbook.")
    )
  );
  let right = doc.createElement("aside");
  if (right.className = "xve-backstage-properties", right.append(heading(page, t("Properties"), "h3")), workbook) {
    let { cells, formulas } = countCells(workbook), pivots = workbook.sheets.reduce((n, sheet) => n + (sheet.pivotTables?.length ?? 0), 0);
    left.append(
      heading(page, t("Manage Workbook"), "h3"),
      facts(page, [
        ["Sheets", String(workbook.sheets.length)],
        ["Cells with content", String(cells)],
        ["Formulas", String(formulas)],
        ["Defined names", String(workbook.definedNames.length)],
        ["PivotTables", String(pivots)]
      ])
    );
    let stamp = (value) => value ? new Date(value).toLocaleString(host.ctx.locale()) : "-";
    right.append(
      ...properties(page, workbook),
      facts(page, [
        [
          "Format",
          binaryCopyExtension(host.fileName(), workbook) === "xla" ? t("Excel 97-2003 Add-In (.xla)") : t(FORMAT_NAMES[openedFormat(workbook)])
        ],
        ["Created", stamp(workbook.properties.created)],
        ["Last modified", stamp(workbook.properties.modified)]
      ])
    );
  }
  let layout = doc.createElement("div");
  layout.className = "xve-backstage-columns", layout.append(left, right), content.replaceChildren(heading(page, t("Info")), layout);
}
var escapeHtml = (text3) => text3.replace(/[&<>"']/g, (ch) => `&#${ch.charCodeAt(0)};`), edge = (view) => view ? `${view.style === "double" ? 3 : view.widthPx}px ${view.style} ${view.color}` : "none";
function cellCss(view) {
  let { font } = view, parts = [
    `font-family:${workbookFontFamily(font.family.replace(/[;<>{}]/g, ""))}`,
    `font-size:${font.sizePx}px`,
    `color:${font.color}`,
    `text-align:${view.hAlign === "centerContinuous" ? "center" : view.hAlign === "distributed" || view.hAlign === "fill" ? "justify" : view.hAlign}`,
    `vertical-align:${view.vAlign === "center" ? "middle" : view.vAlign === "top" ? "top" : "bottom"}`,
    `white-space:${view.wrap ? "pre-wrap" : "pre"}`,
    `border-top:${edge(view.borders.top)}`,
    `border-right:${edge(view.borders.right)}`,
    `border-bottom:${edge(view.borders.bottom)}`,
    `border-left:${edge(view.borders.left)}`
  ];
  font.bold && parts.push("font-weight:700"), font.italic && parts.push("font-style:italic");
  let lines = [font.underline ? "underline" : "", font.strike ? "line-through" : ""].filter(
    Boolean
  );
  lines.length && parts.push(`text-decoration:${lines.join(" ")}`), view.indentPx && parts.push(`padding-left:${view.indentPx + 2}px`);
  let fill = view.fill;
  return fill && "background" in fill ? parts.push(`background:${fill.background}`) : fill && "gradient" in fill ? parts.push(`background:${fill.gradient}`) : fill && "pattern" in fill && parts.push(`background:${fill.fg}`), parts.join(";");
}

// src/xlsx/header-image.ts
var urls = /* @__PURE__ */ new WeakMap();
function headerFooterImageUrl(workbook, image) {
  return workbookImageUrl(workbook, image);
}
function workbookImageUrl(workbook, image) {
  if (!/^image\/[a-z0-9+.-]+$/i.test(image.contentType)) return;
  let bytes = workbook.source?.parts.get(image.partName);
  if (!bytes) return;
  let cached = urls.get(bytes);
  if (cached) return cached;
  let binary = "";
  for (let i = 0; i < bytes.length; i += 32768)
    binary += String.fromCharCode(...bytes.subarray(i, i + 32768));
  let url = `data:${image.contentType};base64,${btoa(binary)}`;
  return urls.set(bytes, url), url;
}
function headerFooterImageSize(image, scale) {
  return { width: image.widthPt * 96 * scale / 72, height: image.heightPt * 96 * scale / 72 };
}

// src/xlsx/print-header.ts
function printPageHeaders(workbook, sheetIndex, layout, page, title, options) {
  let sheet = workbook.sheets[sheetIndex], setup = sheet.pageSetup ?? {}, number = (setup.firstPageNumber ?? 1) + page - 1, text3 = pageHeaderFooter(setup, page, number), context = {
    page: number,
    pages: layout.pages.length,
    sheet: sheet.name,
    file: (options.fileName ?? title).split(/[\\/]/).at(-1),
    ...options.date ? { date: options.date } : {},
    ...options.locale ? { locale: options.locale } : {},
    themeColors: workbook.theme.colors
  }, left = (setup.alignWithMargins === false ? 0.7 : layout.margins.left) * 96, right = (setup.alignWithMargins === false ? 0.7 : layout.margins.right) * 96, size = 1056 / 72 * (setup.scaleWithDoc === false ? 1 : layout.scale), band2 = (kind, value) => {
    if (!value) return "";
    let sections = renderHeaderFooterRuns(value, context).sections, runs = (section) => sections[section].map(({ text: text4, style: style2, picture }) => {
      if (picture) {
        let image = headerFooterPicture(sheet, kind, section, page, number), url = image ? headerFooterImageUrl(workbook, image) : void 0;
        if (!image || !url) return "";
        let { width, height } = headerFooterImageSize(
          image,
          setup.scaleWithDoc === false ? 1 : layout.scale
        );
        return `<img src="${escapeHtml(url)}" alt="" style="width:${width}px;height:${height}px;vertical-align:top">`;
      }
      let css2 = [
        style2.font ? `font-family:${workbookFontFamily(style2.font.replace(/[;<>{}]/g, ""))}` : "",
        style2.size ? `font-size:${style2.size / 11 * size}px` : "",
        style2.color ? `color:${style2.color}` : "",
        `font-weight:${style2.bold ? 700 : 400}`,
        `font-style:${style2.italic ? "italic" : "normal"}`,
        `text-decoration:${[style2.underline || style2.doubleUnderline ? "underline" : "", style2.strike ? "line-through" : ""].filter(Boolean).join(" ") || "none"}${style2.doubleUnderline ? ";text-decoration-style:double" : ""}`,
        style2.superscript ? "vertical-align:super;font-size:smaller" : "",
        style2.subscript ? "vertical-align:sub;font-size:smaller" : ""
      ].filter(Boolean).join(";");
      return `<span style="${escapeHtml(css2)}">${escapeHtml(text4)}</span>`;
    }).join("");
    return `<div class="xve-print-${kind}" style="position:absolute;${kind === "header" ? "top" : "bottom"}:${layout.margins[kind] * 96}px;left:${left}px;right:${right}px;font-size:${size}px;display:flex;line-height:1.2">${["left", "center", "right"].map((section) => `<span style="width:33.333%;white-space:pre-wrap;text-align:${section};overflow:hidden">${runs(section)}</span>`).join("")}</div>`;
  };
  return band2("header", text3.header) + band2("footer", text3.footer);
}

// src/xlsx/print-pages.ts
function pageTable(workbook, sheetIndex, page, options = {}) {
  let sheet = workbook.sheets[sheetIndex], metrics = createGridMetrics(sheet, { zoom: 100 }), headings = options.headings ?? !!sheet.printOptions?.headings, gridLines = options.gridLines ?? !!sheet.printOptions?.gridLines, merges = createPrintMergeIndex(sheet.merges, page.rows, page.columns), tableStyleAt = sheet.tables.length ? tableStyles(workbook, sheet) : void 0, columns = `${headings ? '<col style="width:24px">' : ""}${page.columns.map((col) => `<col style="width:${metrics.colWidth(col)}px">`).join("")}`, header = headings ? `<tr style="height:24px"><th></th>${page.columns.map((col) => `<th>${formatAddress({ row: 0, col }).replace(/\d+$/, "")}</th>`).join("")}</tr>` : "", rows = page.rows.map((row2) => {
    let cells = page.columns.map((col) => {
      let merge = merges.at(row2, col);
      if (merge && (row2 !== merge.row || col !== merge.col)) return "";
      let at = { row: merge?.range.start.row ?? row2, col: merge?.range.start.col ?? col }, tableStyle = tableStyleAt?.(at.row, at.col), view = cellView(workbook, sheetIndex, at.row, at.col, void 0, {
        merged: !!merge,
        ...options.printErrors && { printErrors: true },
        ...tableStyle ? { tableStyle } : {}
      }), css2 = cellCss(view);
      if (gridLines)
        for (let side of ["top", "right", "bottom", "left"])
          view.borders[side] || (css2 += `;border-${side}:1px solid #d9d9d9`);
      return `<td${`${merge && merge.colspan > 1 ? ` colspan="${merge.colspan}"` : ""}${merge && merge.rowspan > 1 ? ` rowspan="${merge.rowspan}"` : ""}`} style="${escapeHtml(css2)}">${escapeHtml(view.text)}</td>`;
    }).join("");
    return `<tr style="height:${metrics.rowHeight(row2)}px">${headings ? `<th>${row2 + 1}</th>` : ""}${cells}</tr>`;
  }).join("");
  return `<table style="width:${page.width + (headings ? 24 : 0)}px"><colgroup>${columns}</colgroup><tbody>${header}${rows}</tbody></table>`;
}
function buildPrintHtml(workbook, sheetIndex, title, options = {}) {
  let headerOptions = { date: /* @__PURE__ */ new Date(), ...options }, layout = paginateWorksheet(workbook, sheetIndex), sheet = workbook.sheets[sheetIndex], pages = layout.pages.map((page) => {
    let headings = sheet.printOptions?.headings ? 24 : 0, left = sheet.printOptions?.horizontalCentered ? Math.max(0, (layout.contentWidth - (page.width + headings) * layout.scale) / 2) : 0, top = sheet.printOptions?.verticalCentered ? Math.max(0, (layout.contentHeight - (page.height + headings) * layout.scale) / 2) : 0;
    return `<section class="xve-print-page" data-page="${page.number}" style="position:relative;width:${layout.paperWidth}px;height:${layout.paperHeight}px;padding:${layout.margins.top}in ${layout.margins.right}in ${layout.margins.bottom}in ${layout.margins.left}in">${printPageHeaders(workbook, sheetIndex, layout, page.number, title, headerOptions)}<div class="xve-print-content" style="width:${layout.contentWidth}px;height:${layout.contentHeight}px"><div style="position:absolute;left:${left}px;top:${top}px;transform:scale(${layout.scale});transform-origin:top left">${pageTable(workbook, sheetIndex, page, { printErrors: true })}</div></div></section>`;
  }).join("");
  return `<!doctype html><html><head><meta charset="utf-8"><title>${escapeHtml(title)}</title><style>
@page{size:${layout.paperWidth / 96}in ${layout.paperHeight / 96}in;margin:0}
body{margin:0;background:#e8eaed;font-family:"Calibri","Carlito",sans-serif}.xve-print-page{box-sizing:border-box;background:white;margin:16px auto;box-shadow:0 1px 5px #0003;overflow:hidden;break-after:page}.xve-print-content{position:relative;overflow:hidden}
table{border-collapse:collapse;table-layout:fixed}td{overflow:hidden;padding:0 3px;box-sizing:border-box;line-height:1.2}th{box-sizing:border-box;font-size:12px;font-weight:400;color:#444;border:1px solid #ccc;overflow:hidden}
@media print{body{background:white}.xve-print-page{margin:0;box-shadow:none}.xve-print-page:last-child{break-after:auto}}
</style></head><body>${pages}</body></html>`;
}
var PRINT_FRAME_TIMEOUT_MS = 6e4, pendingFrames = /* @__PURE__ */ new WeakMap();
function printHtml(doc, html, waitForFonts) {
  pendingFrames.get(doc)?.();
  let frame = doc.createElement("iframe");
  frame.setAttribute("aria-hidden", "true"), frame.tabIndex = -1, frame.setAttribute("sandbox", "allow-same-origin allow-modals"), frame.style.cssText = "position:fixed;right:0;bottom:0;width:0;height:0;border:0;visibility:hidden", doc.body.append(frame);
  let target52 = frame.contentWindow, frameDoc = frame.contentDocument;
  if (!target52 || !frameDoc) {
    frame.remove();
    return;
  }
  frameDoc.open(), frameDoc.write(html), frameDoc.close();
  let safety, cleanup = () => {
    safety !== void 0 && clearTimeout(safety), target52.removeEventListener("afterprint", cleanup), frame.remove(), pendingFrames.get(doc) === cleanup && pendingFrames.delete(doc);
  };
  pendingFrames.set(doc, cleanup), target52.addEventListener("afterprint", cleanup), safety = setTimeout(cleanup, PRINT_FRAME_TIMEOUT_MS);
  let start = () => setTimeout(() => {
    if (frame.isConnected)
      try {
        target52.focus(), target52.print();
      } catch (error) {
        cleanup(), console.error("xlsx-editor: printing failed", error);
      }
  }, 50);
  waitForFonts ? waitForFonts(frameDoc).then(start) : start();
}
async function printWorkbook(doc, workbook, sheetIndex, title, fonts = []) {
  let html = buildPrintHtml(workbook, sheetIndex, title);
  if (!fonts.length) return printHtml(doc, html);
  printHtml(doc, ...(await import('./print-fonts-Y5EOJPW5.js')).printWithFonts(html, fonts));
}
function tile(page, label, run, template) {
  let { doc } = page, button5 = doc.createElement("button");
  button5.type = "button", button5.className = "xve-backstage-tile";
  let preview = doc.createElement("span");
  preview.className = "xve-backstage-tile-preview", template && (preview.dataset.template = template);
  let text3 = doc.createElement("span");
  return text3.textContent = label, button5.append(preview, text3), button5.setAttribute("aria-label", label), button5.addEventListener("click", run), button5;
}
function renderNew(page) {
  let { t, host, doc } = page, tiles = doc.createElement("div");
  tiles.className = "xve-backstage-tiles", tiles.append(tile(page, t("Blank workbook"), runFile(page, "new")));
  for (let template of TEMPLATES) {
    let button5 = tile(
      page,
      t(template.label),
      () => {
        host.close(), host.newFromTemplate(template.id);
      },
      template.id
    );
    button5.title = t(template.description), tiles.append(button5);
  }
  page.content.replaceChildren(heading(page, t("New")), tiles);
}
function renderSaveAs(page) {
  let { t, host, doc } = page, name = doc.createElement("input");
  name.type = "text", name.value = host.fileName().replace(/\.[^.]+$/, "");
  let format2 = doc.createElement("select"), workbook = host.ctx.workbook(), source = currentExtension(host.fileName(), workbook), binary = binaryCopyExtension(host.fileName(), workbook), pending2 = host.ctx.hasVbaEdits?.(), workbookExtension = pending2 && source !== "xlam" ? source === "xltm" || source === "xltx" ? "xltm" : "xlsm" : source, labels = {
    ods: "OpenDocument Spreadsheet (*.ods)",
    fods: "Flat OpenDocument Spreadsheet (*.fods)",
    xlsm: "Excel Macro-Enabled Workbook (*.xlsm)",
    xltx: "Excel Template (*.xltx)",
    xltm: "Excel Macro-Enabled Template (*.xltm)",
    xlam: "Excel Add-In (*.xlam)",
    xlsx: "Excel Workbook (*.xlsx)"
  }, macro = pending2 || saveExtension("", workbook, "workbook") === "xlsm", workbookFormats = /* @__PURE__ */ new Set([
    workbookExtension,
    macro ? "xlsm" : "xlsx",
    macro ? "xltm" : "xltx",
    "xlam",
    "ods",
    "fods"
  ]);
  format2.append(
    ...[...workbookFormats].map((extension) => new Option(t(labels[extension]), extension)),
    new Option(t("CSV UTF-8 (Comma delimited) (*.csv), current sheet only"), "csv")
  ), (binary === "xls" || binary === "xla") && (!pending2 || workbook?.legacyVbaCopy && workbook.vba?.trusted && !hasDetachedVbaEdits(workbook)) && format2.append(
    new Option(
      t(binary === "xla" ? "Excel 97-2003 Add-In (.xla)" : "Excel 97-2003 Workbook (.xls)"),
      binary
    )
  ), workbook?.format === "xlsb" && !workbook.signatures && !workbook.vba?.suspicious && (!pending2 || workbook.vba?.trusted && !workbook.vba.signed && !hasDetachedVbaEdits(workbook)) && format2.append(new Option(t("Excel Binary Workbook (.xlsb)"), "xlsb"));
  let save = () => {
    let base = name.value.trim();
    if (!base) return;
    let csv = format2.value === "csv";
    runFile(page, csv ? "exportCsv" : "saveAs", withExtension(base, csv ? "csv" : format2.value))();
  };
  name.addEventListener("keydown", (event) => {
    event.key === "Enter" && save();
  }), page.content.replaceChildren(
    heading(page, t("Save As")),
    paragraph(page, t("Save a copy of this workbook to your device."), "xve-backstage-muted"),
    labelled(page, t("File name"), name),
    labelled(page, t("Format"), format2),
    primary(page, t("Save"), save)
  );
}
function renderPrint(page) {
  let { t, host } = page, workbook = host.ctx.workbook(), sheet = host.ctx.activeSheet(), area = workbook ? printRange(workbook, sheet) : void 0, hasPrintArea = !!workbook?.sheets[sheet]?.pageSetup?.printArea;
  page.content.replaceChildren(
    heading(page, t("Print")),
    primary(page, t("Print"), runFile(page, "print")),
    facts(page, [
      ["Sheet", workbook?.sheets[sheet]?.name ?? "-"],
      [hasPrintArea ? "Print area" : "Used range", area ? formatRange(area) : t("Empty sheet")]
    ]),
    paragraph(
      page,
      t(
        "Browser printing includes page setup, manual breaks, leading print titles and header/footer fields. Drawings and unsupported formatting are preserved but not rendered."
      ),
      "xve-backstage-muted"
    )
  );
}
function renderExport(page) {
  let { t } = page;
  page.content.replaceChildren(
    heading(page, t("Export")),
    card(
      page,
      t("Create a PDF"),
      t("Opens the print dialog; choose Save as PDF as the destination."),
      primary(page, t("Create PDF"), runFile(page, "print"))
    ),
    card(
      page,
      t("Save a copy as XLSX"),
      t("Download the workbook as an Excel .xlsx file."),
      primary(page, t("Save a copy as XLSX"), runFile(page, "export"))
    ),
    card(
      page,
      t("Export the current sheet as CSV"),
      t("Download the values of the current sheet as CSV UTF-8, as the cells display them."),
      primary(page, t("Export as CSV"), runFile(page, "exportCsv"))
    )
  );
}

// src/xlsx/backstage/cloud-labels.ts
function cloudLabels(t) {
  return {
    signInHeading: t("Sign in to {provider}"),
    signInText: t("Sign in to open and save your files in {provider}."),
    signIn: t("Sign in"),
    signOut: t("Sign out"),
    providers: t("Places"),
    recent: t("Recent"),
    myFiles: t("My files"),
    location: t("Location"),
    searchPlaceholder: t("Search files"),
    openLink: t("Open from a link"),
    openLinkPlaceholder: t("Paste a sharing link"),
    openLinkButton: t("Open"),
    files: t("Files"),
    name: t("Name"),
    modified: t("Modified"),
    size: t("Size"),
    loadMore: t("Load more"),
    loading: t("Loading"),
    empty: t("There are no files here."),
    emptySearch: t("No files match your search."),
    unsupported: t("This file cannot be opened here"),
    opening: t("Opening {name}"),
    openingPercent: t("Opening {name} ({percent}%)"),
    cancel: t("Cancel"),
    folder: t("Folder"),
    failed: t("Something went wrong.")
  };
}

// src/xlsx/backstage/pages-open.ts
var lastPlace = /* @__PURE__ */ new WeakMap();
function device(page) {
  let { t } = page;
  return [
    paragraph(
      page,
      t(
        "Open an Excel workbook (.xlsx, .xlsm, .xltx, .xltm, .xlam, .xlsb, .xls, .xla), an OpenDocument spreadsheet (.ods) or a CSV file from this device."
      )
    ),
    primary(page, t("Browse..."), runFile(page, "open")),
    paragraph(page, t("Files are processed entirely in the browser."), "xve-backstage-muted")
  ];
}
function renderOpen(page) {
  let { t, host, doc } = page, providers = host.fileProviders?.() ?? [];
  if (!providers.length) {
    page.content.replaceChildren(heading(page, t("Open")), ...device(page));
    return;
  }
  defineOpenPlaces();
  let places = doc.createElement("office-ui-open-places");
  places.providers = providers, places.accept = ["xlsx"], places.labels = { ...cloudLabels(t), thisDevice: t("This device"), places: t("Places") }, places.locale = host.options().locale, places.selected = lastPlace.get(host) ?? places.selected, places.addEventListener(
    "office-open-place-change",
    (event) => lastPlace.set(host, event.detail.place)
  ), places.addEventListener("office-cloud-file-open", (event) => {
    event.stopPropagation(), host.openCloudFile?.(event.detail.file);
  }), places.append(...device(page)), page.content.replaceChildren(heading(page, t("Open")), places);
}

// src/xlsx/backstage/pages-account.ts
function renderAccount(page) {
  let { t, host, doc } = page, profile = (host.customization?.() ?? EMPTY_EXCEL_CUSTOMIZATION).account, services;
  if (host.fileProviders?.().length && (defineConnectedServices(), services = doc.createElement("office-ui-connected-services"), services.providers = host.fileProviders?.() ?? [], services.labels = connectedServicesLabels(t)), !profile) {
    page.content.replaceChildren(heading(page, t("Account")), ...services ? [services] : []);
    return;
  }
  defineAccount();
  let account = doc.createElement("office-ui-account");
  account.hostProfile = {
    name: profile.name,
    ...profile.email ? { email: profile.email } : {},
    ...profile.organization ? { organization: profile.organization } : {},
    ...profile.avatarUrl ? { avatarUrl: profile.avatarUrl } : {},
    ...profile.manageUrl ? { manageUrl: profile.manageUrl } : {},
    ...profile.signOut ? { canSignOut: true } : {}
  }, account.hostLabels = {
    heading: t("Account"),
    manage: t("Manage Account"),
    signOut: t("Sign Out")
  }, account.addEventListener("office-account-sign-out", () => profile.signOut?.()), services && account.append(services), page.content.replaceChildren(account);
}

// src/xlsx/backstage/pages-share.ts
var STATUS = {
  off: "Not sharing.",
  connecting: "Connecting...",
  connected: "Connected.",
  disconnected: "Disconnected. Changes are kept and sent when the connection returns.",
  error: "The connection failed. Changes are kept and sent when the connection returns."
};
function renderShare(page) {
  let { t, doc } = page, share = page.host.share;
  if (!share) {
    page.content.replaceChildren(heading(page, t("Share")));
    return;
  }
  let state = share.state(), status = paragraph(
    page,
    t(
      state.status === "connected" && !state.synced ? "Joining the session..." : STATUS[state.status]
    ),
    "xve-share-status"
  );
  status.setAttribute("role", "status");
  let children = [
    heading(page, t("Share")),
    paragraph(
      page,
      t(
        "Edit this workbook together with other people. Everyone who joins the same session sees changes as they are made."
      )
    )
  ];
  if (state.active && children.push(paragraph(page, t("Session: {room}", { room: state.roomId ?? "" }))), children.push(status), state.active) {
    definePresence();
    let people = doc.createElement("office-ui-presence");
    people.className = "xve-share-people", people.setAttribute("label", t("People in this session")), people.participants = participants(state), children.push(people);
  }
  let open = primary(page, t("Share with people"), () => share.open());
  if (open.dataset.share = "open", children.push(open), state.active) {
    let stop = primary(page, t("Stop sharing"), () => share.stop());
    stop.dataset.share = "stop", children.push(stop);
  }
  children.push(
    paragraph(
      page,
      t(
        "Cell values, formulas, formats, sheets, rows, columns, merges and names are shared. Charts, pictures, comments, conditional formats, data validation, tables and page setup stay in this window."
      ),
      "xve-backstage-muted"
    ),
    paragraph(
      page,
      t(
        "Without a server set by the page, a session connects only windows and tabs of this browser. Nothing is uploaded."
      ),
      "xve-backstage-muted"
    )
  ), page.content.replaceChildren(...children);
}
function participants(state) {
  return state.people.map((person) => ({
    id: String(person.clientId),
    name: person.name,
    color: person.color,
    ...person.self ? { self: true } : {}
  }));
}
var PAGES = [
  ["info", "Info"],
  ["new", "New"],
  ["open", "Open"],
  ["saveAs", "Save As"],
  ["print", "Print"],
  ["share", "Share"],
  ["export", "Export"],
  ["account", "Account"]
], RENDERERS = {
  info: renderInfo,
  new: renderNew,
  open: renderOpen,
  saveAs: renderSaveAs,
  print: renderPrint,
  share: renderShare,
  export: renderExport,
  account: renderAccount
};
function createBackstage(host) {
  let { ctx } = host, doc = ctx.host.ownerDocument;
  defineBackstage();
  let element = doc.createElement("office-ui-backstage");
  element.className = "xve-backstage", element.setAttribute("part", "backstage");
  let contents = /* @__PURE__ */ new Map();
  for (let [page] of PAGES) {
    let content = doc.createElement("div");
    content.className = "xve-backstage-content", content.dataset.backstagePage = page, content.hidden = true, contents.set(page, content), element.append(content);
  }
  let custom = () => host.customization?.() ?? EMPTY_EXCEL_CUSTOMIZATION, hasAccount = () => !!host.fileProviders?.().length || !!custom().account, hostPages = createHostBackstagePages(element, {
    context: (region) => host.regionContext(region),
    pageClass: "xve-backstage-content",
    label: "[xlsx-editor]"
  }), current = "info", options, optionsRequest = 0, show = (page) => {
    current = page, RENDERERS[page]({ host, content: contents.get(page), t: ctx.t, doc });
  }, showOptions = async (category) => {
    let request = ++optionsRequest;
    if (!options)
      try {
        let { createExcelOptions } = await import('./options-dialog-CF5QBN53.js'), customization = custom();
        if (request !== optionsRequest || !element.isConnected || customization.fileHidden || customization.backstagePages.has("options"))
          return;
        options = createExcelOptions(host), element.after(options.element);
      } catch (error) {
        request === optionsRequest && element.isConnected && ctx.toast(ctx.t(error instanceof Error ? error.message : String(error)), "error");
        return;
      }
    element.open && element.close(), host.close(), options.show(category);
  };
  element.addEventListener("office-backstage-select", (event) => {
    let id = event.detail.id;
    optionsRequest++, !hostPages.show(id) && (id === "save" ? (host.close(), host.fileCommand("save")) : id === "close" ? (host.close(), host.fileCommand("close")) : id === "options" ? showOptions() : contents.has(id) && show(id));
  }), element.addEventListener("office-backstage-close", (event) => {
    event.detail.reason !== "api" && host.close();
  });
  let relocalize = () => {
    element.setAttribute("label", ctx.t("File")), element.setAttribute("back-label", ctx.t("Back to workbook"));
    let item = (id, label2, group) => ({
      id,
      label: ctx.t(label2),
      ...group ? { group } : {}
    }), label = new Map(PAGES), page = (id) => item(id, label.get(id));
    hostPages.setPages(custom().extraPages);
    let hidden = custom().backstagePages, noAccount = !hasAccount();
    element.items = hostPages.items(
      [
        page("info"),
        page("new"),
        page("open"),
        item("save", "Save"),
        page("saveAs"),
        page("print"),
        page("share"),
        page("export"),
        item("close", "Close"),
        page("account"),
        item("options", "Options", "footer")
      ].filter((entry) => !hidden.has(entry.id) && !(noAccount && entry.id === "account"))
    ), options?.relocalize(), element.open && show(current);
  };
  return relocalize(), {
    element,
    open(requested = "info") {
      if (custom().fileHidden) return;
      let page = custom().backstagePages.has(requested === "customize" ? "options" : requested) || requested === "account" && !hasAccount() ? "info" : requested;
      if (page === "options" || page === "customize")
        return showOptions(page === "customize" ? "ribbon" : void 0);
      optionsRequest++, show(page), element.show(page);
    },
    close() {
      optionsRequest++, element.close();
    },
    get isOpen() {
      return element.open;
    },
    relocalize,
    refresh(page) {
      element.open && current === page && show(page);
    },
    applyCustomization() {
      custom().fileHidden && element.open && (element.close(), host.close()), relocalize(), hostPages.refresh();
    },
    destroy() {
      optionsRequest++, hostPages.destroy();
    }
  };
}

// src/xlsx/dialogs/package-password.ts
function packagePassword(ctx, saving2 = false) {
  let input = textInput(ctx);
  input.type = "password", input.autocomplete = saving2 ? "new-password" : "current-password";
  let again = textInput(ctx);
  return again.type = "password", again.autocomplete = "new-password", showDialog(ctx, {
    name: saving2 ? "encrypt-workbook" : "open-password",
    heading: saving2 ? "Encrypt Workbook" : "Password required",
    body: [
      field(ctx, "Password:", input),
      ...saving2 ? [field(ctx, "Confirm password:", again)] : []
    ],
    opened: () => input.focus(),
    submit: () => input.value ? saving2 && input.value !== again.value ? invalid(ctx, again, "Confirmation password is not identical.") : input.value : invalid(ctx, input, "Enter a password.")
  });
}
var lowerName = (name) => name.replace(/^\//, "").toLowerCase(), ZIP_MAGIC = [80, 75, 3, 4], isZipPackage = (bytes) => ZIP_MAGIC.every((value, index) => bytes[index] === value), loadOptions = (options) => ({
  ...options.fileName === void 0 ? {} : { fileName: options.fileName },
  ...options.password === void 0 ? {} : { password: options.password },
  ...options.limits === void 0 ? {} : { limits: options.limits },
  ...options.csv === void 0 ? {} : { csv: options.csv }
});
async function readWorkbook(input, options = {}) {
  let bytes = input instanceof Uint8Array ? input : new Uint8Array(input);
  if (options.password === void 0 && isZipPackage(bytes)) {
    let workbook;
    try {
      workbook = await loadXlsx(bytes, options.limits ? { limits: options.limits } : {});
    } catch {
    }
    let parts = new Set([...workbook?.source?.parts.keys() ?? []].map(lowerName));
    if (workbook && !parts.has("xl/workbook.bin")) return workbook;
  }
  let { loadWorkbook } = await import('ooxml-core/xlsx/load');
  return loadWorkbook(bytes, loadOptions(options));
}

// src/xlsx/workbook-opener.ts
var DEFAULT_OPEN_LIMITS = {
  pageMs: 250,
  pageWorkCap: 25e7,
  startMs: 1e4,
  readMs: 6e4,
  calculateMs: 1e4
}, STOP_GRACE_MS = 5e3, IDLE_MS = 3e4, WorkerPool = class {
  constructor(create) {
    this.create = create;
  }
  create;
  idle;
  idleTimer;
  /** Workers whose script has run (they said `ready`). */
  started = /* @__PURE__ */ new WeakSet();
  /** An idle worker or a new one; undefined when none can start. */
  acquire() {
    clearTimeout(this.idleTimer);
    let idle = this.idle;
    if (this.idle = void 0, idle) return idle;
    try {
      return this.create();
    } catch {
      return;
    }
  }
  /** Whether `worker` has started; one still starting says so while it waits. */
  hasStarted(worker) {
    return this.started.has(worker);
  }
  markStarted(worker) {
    this.started.add(worker);
  }
  release(worker) {
    if (worker.onmessage = (event) => {
      event.data.kind === "ready" && this.started.add(worker);
    }, worker.onerror = null, this.idle) return worker.terminate();
    this.idle = worker, this.idleTimer = setTimeout(() => {
      this.idle === worker && (this.idle = void 0, worker.terminate());
    }, IDLE_MS);
  }
  discard(worker) {
    worker.onmessage = null, worker.onerror = null, worker.terminate();
  }
};
function calculateInWorker(pool, bytes, options, limits) {
  return new Promise((resolve) => {
    let worker = pool.acquire();
    if (!worker) return resolve({ kind: "unavailable" });
    let timer, finish = (outcome, discard = false) => {
      clearTimeout(timer), discard ? pool.discard(worker) : pool.release(worker), resolve(outcome);
    }, arm = (ms) => {
      clearTimeout(timer), timer = setTimeout(() => finish({ kind: "stopped" }, true), ms);
    };
    worker.onmessage = (event) => {
      let message = event.data;
      switch (message.kind) {
        case "ready":
          return pool.markStarted(worker), arm(limits.readMs);
        case "read":
          return arm(limits.calculateMs + STOP_GRACE_MS);
        case "done":
        case "skipped":
          return finish(message);
        case "stopped":
          return finish({ kind: "stopped" });
        case "error":
          return finish({ kind: "unavailable" }, true);
      }
    }, worker.onerror = (event) => {
      event.preventDefault?.(), finish({ kind: "unavailable" }, true);
    }, pool.hasStarted(worker) ? arm(limits.readMs) : timer = setTimeout(() => finish({ kind: "unavailable" }, true), limits.startMs);
    try {
      let copy = (bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes)).slice(), request = {
        bytes: copy.buffer,
        timeLimitMs: limits.calculateMs,
        ...loadOptions(options)
      };
      worker.postMessage(request, [copy.buffer]);
    } catch {
      finish({ kind: "unavailable" }, true);
    }
  });
}
function calculateOnPage(workbook, bounds) {
  try {
    let { ran, stopped } = calculateOnOpen(workbook, bounds);
    return { workbook, calculated: ran && !stopped, calculationStopped: !!stopped };
  } catch (error) {
    return console.error(error), { workbook, calculated: false, calculationStopped: false };
  }
}
function createWorkbookOpener(factory, limits = DEFAULT_OPEN_LIMITS) {
  let create = (typeof Worker > "u" ? void 0 : () => new Worker(new URL("./xlsx-open-worker.js", import.meta.url), { type: "module" })), pool = create && new WorkerPool(create), whole = { timeLimitMs: limits.calculateMs };
  return async (bytes, options) => {
    let started = performance.now(), workbook = await readWorkbook(bytes, options);
    if (options.deferCalculation || !needsCalculationOnOpen(workbook))
      return { workbook, calculated: false, calculationStopped: false };
    if (!pool) return calculateOnPage(workbook, whole);
    let first = calculateOnPage(workbook, {
      timeLimitMs: Math.max(limits.pageMs, performance.now() - started),
      workCap: limits.pageWorkCap
    });
    if (!first.calculationStopped) return first;
    let outcome = await calculateInWorker(pool, bytes, options, limits);
    switch (outcome.kind) {
      case "done":
        return applyCalculatedCells(workbook, outcome.cells), { workbook, calculated: true, calculationStopped: false };
      case "stopped":
        return { workbook, calculated: false, calculationStopped: true };
      default:
        return calculateOnPage(workbook, whole);
    }
  };
}
var painter, loading, loadedChartPainter = () => painter;
function loadChartPainter() {
  return loading ??= Promise.all([import('./chart-paint-WADD6ZGL.js'), loadXlsxChartEngine()]).then(
    ([module]) => painter = module,
    (error) => {
      throw loading = void 0, error;
    }
  ), loading;
}
function prepareChartPainter(workbook) {
  return painter || !workbookHasCharts(workbook) ? void 0 : loadChartPainter();
}

// src/xlsx/editor-files.ts
var toError = (cause) => cause instanceof Error ? cause : new Error(String(cause)), sharedOpener, sharedWorkbookOpener = () => sharedOpener ??= createWorkbookOpener(), openWorkbook = (bytes, options) => sharedWorkbookOpener()(bytes, options);
function reportError(core, cause) {
  let error = toError(cause);
  return emit(core.host, "workbook-error", { error, message: error.message }), core.shell?.toast(error.message, "error"), error;
}
function showWorkbook(core, workbook, fileName, chrome, calculate = true, openedEncrypted = false) {
  let calculationStopped = core.setWorkbook(workbook, { calculate });
  return core.openedEncrypted = openedEncrypted, core.fileName = fileName, chrome?.fileNameChanged(), chrome?.setSaveState("saved"), emit(core.host, "workbook-change", { workbook }), calculationStopped;
}
async function loadInto(core, bytes, fileName, chrome, cloud, restored, replace) {
  let restoring = !!restored, generation = ++core.loadGeneration, limits = core.limits && { ...core.limits }, protectOriginal = restoring && (requiresExcelSave(core) || requiresSignatureCopy(core) || requiresMacroCopy(core.workbook) || requiresConversionCopy(core.workbook)), recoveryAllowed = false, loaded, csv = csvImportOptions();
  core.loading = true, core.requestRender();
  try {
    core.webfonts.prefetch(bytes);
    let password, workbook, calculationStopped = !1, deferCalculation = core.imageProvider !== void 0;
    for (; ; )
      try {
        ({ workbook, calculationStopped } = await openWorkbook(bytes, {
          deferCalculation,
          csv,
          ...limits === void 0 ? {} : { limits },
          ...fileName ? { fileName } : {},
          ...password === void 0 ? {} : { password }
        }));
        break;
      } catch (error) {
        if (generation !== core.loadGeneration) return;
        let { isOoxmlCryptoError } = await import('ooxml-core/xlsx/load');
        if (replace || !isOoxmlCryptoError(error) || error.code === "data-integrity" || !core.host.isConnected)
          throw error;
        if (error.code === "incorrect-password" && core.ctx.toast(core.ctx.t(error.message), "warning"), password = await packagePassword(core.ctx), password === void 0 || generation !== core.loadGeneration) return;
      }
    if (generation !== core.loadGeneration || (await Promise.all([
      core.webfonts.prepare(workbook),
      hostFontsSettled(core.hostFonts),
      prepareChartPainter(workbook)
    ]), generation !== core.loadGeneration)) return;
    let stoppedOnPage = replace ? replace(workbook, deferCalculation) : showWorkbook(
      core,
      workbook,
      fileName || core.fileName || DEFAULT_FILE_NAME,
      chrome,
      deferCalculation,
      password !== void 0
    );
    if (workbook.format === "ods" && workbook.hasBasicCatalog && !workbook.vba && core.workbook === workbook) {
      let snapshot = Uint8Array.from(bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes));
      core.vba.document({ basic: "spreadsheet", bytes: () => snapshot });
    }
    if ((calculationStopped || stoppedOnPage) && core.shell?.toast(
      core.ctx.t(
        "Formulas were not all recalculated on open because it took too long or needed too much memory. Some values shown are the saved ones; press F9 to recalculate."
      ),
      "warning"
    ), replace) return;
    cloud && (core.fileStorage = cloud.storage, cloud.canEdit || (core.setFileReadOnly(!0), core.shell?.toast(
      core.ctx.t("This workbook is read-only because the file cannot be edited."),
      "info"
    ))), workbook.warnings.length && emit(core.host, "workbook-warning", { warnings: [...workbook.warnings] });
    let notes = [...formatNotes(workbook, core.ctx.t), ...contentNotes(workbook, core.ctx.t)];
    notes[0] && core.shell?.toast(notes[0], "info"), recoveryAllowed = password === void 0, loaded = { workbook, fileName: core.fileName }, restoring && (core.dirty.set(!0), chrome?.setSaveState("dirty"));
  } catch (cause) {
    if (generation !== core.loadGeneration) return;
    throw replace && isReplacementRefusal(cause) ? cause : reportError(core, cause);
  } finally {
    generation === core.loadGeneration && (core.loading = false, core.requestRender(), fileName && recoveryAllowed && core.recovery?.opened(
      {
        name: fileName,
        original: bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes),
        protectOriginal: protectOriginal || restoring && requiresExcelSave(core),
        restore: (snapshot, entry) => loadInto(core, snapshot, fileName, chrome, cloud, entry)
      },
      restored
    ), loaded && core.workbook === loaded.workbook && emit(core.host, "workbook-load", {
      workbook: loaded.workbook,
      fileName: loaded.fileName,
      sheetCount: loaded.workbook.sheets.length
    }));
  }
}
async function replaceInto(core, bytes, chrome) {
  let { revision, workbook: before } = core, check = () => assertReplaceable({
    open: core.host.isConnected && !!before && core.workbook === before,
    readOnly: core.readOnly,
    // A room still being joined would replace the content just as well.
    shared: core.collab.busy || !!core.collab.wanted,
    changed: core.revision !== revision || !!core.ctx.grid()?.isEditing()
  });
  if (check(), core.loading) throw new Error("Wait for the workbook to finish loading.");
  let shown3 = false;
  await loadInto(core, bytes, void 0, chrome, void 0, void 0, (workbook, calculate) => (check(), shown3 = !0, showReplacement(core, before, workbook, calculate, chrome))), assertReplaceable({ open: shown3 });
}
function showReplacement(core, before, workbook, calculate, chrome) {
  let name = before.sheets[core.activeSheet]?.name, { active: active2, anchor, ranges } = core.selection.get(), protect = requiresMacroCopy(before) || requiresSignatureCopy(core) || !!before.vba?.hasProject && !workbook.vba?.hasProject;
  keepSaveFormat(before, workbook);
  let sheet = workbook.sheets.findIndex(
    (candidate) => candidate.name === name && candidate.state === "visible"
  );
  sheet >= 0 && (workbook.activeSheet = sheet);
  let stopped = core.setWorkbook(workbook, { calculate, sameFile: true });
  return protect && core.recovery?.protect(), sheet >= 0 ? core.selection.set({ sheet, active: active2, anchor, ranges }) : emit(core.host, "sheet-change", {
    index: core.activeSheet,
    name: workbook.sheets[core.activeSheet]?.name ?? ""
  }), chrome?.setSaveState("dirty"), emit(core.host, "workbook-change", { workbook }), stopped;
}
function confirmDiscard(core, message) {
  let t = core.ctx.t;
  return confirmDialog({
    title: t("Unsaved changes"),
    message: t(message),
    confirmLabel: t("Discard"),
    cancelLabel: t("Cancel"),
    tone: "danger",
    host: core.host
  });
}
async function openCloudFile(core, file, chrome, confirmed) {
  return core.dirty.dirty && !await confirmDiscard(core, "Discard unsaved changes and open another workbook?") ? false : (confirmed?.(), await loadInto(core, file.bytes, file.fileName, chrome, file), core.fileStorage === file.storage);
}
function newInto(core, chrome) {
  core.loadGeneration++;
  let first = `${sheetBaseName(core.ctx.t)}1`;
  showWorkbook(core, createWorkbook({ sheets: [first] }), DEFAULT_FILE_NAME, chrome);
}
function templateInto(core, id, chrome) {
  core.loadGeneration++;
  let workbook = createTemplateWorkbook(id, core.ctx.t);
  showWorkbook(
    core,
    workbook,
    withExtension(
      core.ctx.t(id === "todo" ? "To-do list" : id === "budget" ? "Monthly budget" : "Invoice"),
      "xlsx"
    ),
    chrome
  );
}
function commitDraft(core) {
  let workbook = core.workbook;
  if (!workbook) throw new Error("No workbook is open");
  let grid = core.ctx.grid();
  if (grid?.isEditing() && !grid.commitEdit())
    throw new Error(core.ctx.t("Finish or cancel the current cell edit before saving."));
  if (core.workbook !== workbook) throw new Error("The workbook changed during save.");
  return workbook;
}
async function saveBytes(core, format2 = "xlsx", packageKind, onOdsLoss) {
  return serializeWorkbook(core, commitDraft(core), format2, packageKind, onOdsLoss);
}
async function excelPackage(core, workbook, packageKind, recovery = false) {
  let before = worksheetBindingKey(workbook), requireCurrent = core.vba.saveCheckpoint();
  if (hasDetachedVbaEdits(workbook))
    throw new Error(
      core.ctx.t(
        "Restore the removed sheets with Undo or recover their VBA under File > Info before saving."
      )
    );
  let prepare = !core.vba.hasProjectChanges && addedWorksheetModules(workbook).length > 0, bytes = await saveXlsx(workbook, {
    ...packageKind && { packageKind },
    ...!prepare && { saveVba: (input) => core.vba.save(input, recovery) }
  });
  if (requireCurrent(), core.workbook !== workbook || before !== worksheetBindingKey(workbook) || hasDetachedVbaEdits(workbook))
    throw new Error("The workbook changed during save.");
  return bytes;
}
var outputExtensions = /* @__PURE__ */ new WeakMap();
async function serializeWorkbook(core, workbook, format2, packageKind, onOdsLoss, basicModules) {
  if (format2 === "xlsx") {
    let password = core.savePassword, bytes = await excelPackage(core, workbook, packageKind), extension = core.vba.extensionOf(bytes) ?? saveExtension("", workbook, packageKind), output = bytes;
    if (password !== void 0) {
      let bindings = worksheetBindingKey(workbook), requireCurrent = core.vba.saveCheckpoint(), { encryptOoxmlPackage } = await import('ooxml-core/crypto');
      if (output = await encryptOoxmlPackage(bytes, password), requireCurrent(), bindings !== worksheetBindingKey(workbook) || hasDetachedVbaEdits(workbook))
        throw new Error("The worksheet bindings changed while encrypting the workbook.");
    }
    if (core.workbook !== workbook || password !== core.savePassword)
      throw new Error("The workbook changed during save.");
    return outputExtensions.set(output, extension), output;
  }
  let sheetIndex = core.activeSheet, { saveWorkbook } = await import('ooxml-core/xlsx/load');
  return saveWorkbook(workbook, format2, {
    sheetIndex,
    ...format2 === "ods" || format2 === "fods" ? {
      ods: {
        ...basicModules && { basicModules },
        onLoss: onOdsLoss ?? (() => core.shell?.toast(
          core.ctx.t("Some workbook features could not be preserved in the .ods copy."),
          "info"
        ))
      }
    } : {}
  });
}
var saveFormat = (fileName) => saveExtension(fileName, void 0) === "ods" ? "ods" : "xlsx";
function requiresExcelSave(core) {
  return needsExcelPackage(core.workbook) || core.vba.hasProjectChanges || core.savePassword !== void 0 || core.openedEncrypted;
}
function requiresSignatureCopy(core) {
  return !!core.workbook?.signatures || core.vba.removesSignature;
}
function signatureCopyNotice(core) {
  return core.ctx.t("Saving these changes will remove digital signatures from the copy.");
}
function currentSaveFormat(core) {
  return !requiresExcelSave(core) && currentExtension(core.fileName, core.workbook) === "ods" ? "ods" : "xlsx";
}
async function saveBlob(core) {
  let workbook = core.workbook, fileName = core.fileName, format2 = currentSaveFormat(core), bytes = await saveBytes(core, format2);
  if (core.workbook !== workbook) throw new Error("The workbook changed during save.");
  return blobFor(
    bytes,
    withExtension(fileName, outputExtensions.get(bytes) ?? savedExtension(core, format2))
  );
}
var savedExtension = (core, format2, packageKind) => format2 === "ods" ? "ods" : core.vba.savedExtension ?? saveExtension("", core.workbook, packageKind);
function saveAsPackageKind(fileName) {
  let extension = extensionOf(fileName);
  if (extension === "xlam") return "addin";
  if (extension === "xltx" || extension === "xltm") return "template";
  if (extension === "xlsx" || extension === "xlsm") return "workbook";
}
var saving = /* @__PURE__ */ new WeakSet(), isSaving = (core) => saving.has(core);
function confirmCopy(core, message) {
  let t = core.ctx.t;
  return confirmDialog({
    title: t("Save As"),
    message,
    confirmLabel: t("Save"),
    cancelLabel: t("Cancel"),
    tone: "danger",
    host: core.host
  });
}
function plainCopyNotice(core) {
  return core.ctx.t(
    "This copy will have no password. Anyone with the copy can open it. Set a password under File > Info to save an encrypted Excel workbook."
  );
}
function copyWarnings(core, format2) {
  let warnings = [], t = core.ctx.t;
  return core.recovery?.requiresCopy && warnings.push(t("Save the recovered workbook separately to keep the original file.")), (format2 === "xlsx" ? core.openedEncrypted && core.savePassword === void 0 : core.openedEncrypted || core.savePassword !== void 0) && warnings.push(plainCopyNotice(core)), requiresSignatureCopy(core) && warnings.push(signatureCopyNotice(core)), format2 === "xlsx" ? requiresMacroCopy(core.workbook) && warnings.push(t("Some macro content cannot be saved safely. Keep the original file.")) : (needsExcelPackage(core.workbook) || core.vba.hasProjectChanges || format2 === "csv" && core.workbook?.requiresMacroCopy) && warnings.push(
    t(
      format2 === "ods" ? "An .ods copy cannot keep Excel add-ins or macros. Save a copy and keep the original open?" : "A CSV copy keeps only the current sheet\u2019s values. It cannot keep Excel add-ins or macros."
    )
  ), warnings;
}
function copyPrompt(core, warnings, format2) {
  return format2 === "ods" && (needsExcelPackage(core.workbook) || core.vba.hasProjectChanges) ? warnings.join(`

`) : [...warnings, core.ctx.t("Save a separate copy and keep the original open?")].join(`

`);
}
function checkCopyWarnings(core, format2, approved) {
  for (let warning of copyWarnings(core, format2))
    if (!approved.includes(warning)) throw new Error(warning);
}
async function exportFile(core, requested, format2) {
  if (isSaving(core)) return;
  let workbook = core.workbook, warnings = copyWarnings(core, format2);
  saving.add(core);
  try {
    if (warnings.length && !await confirmCopy(core, copyPrompt(core, warnings, format2)) || core.workbook !== workbook) return;
    let bytes = await saveBytes(core, format2);
    if (core.workbook !== workbook) return;
    checkCopyWarnings(core, format2, warnings);
    let extension = format2 === "csv" ? "csv" : outputExtensions.get(bytes) ?? savedExtension(core, "xlsx"), name = withExtension(requested ?? core.fileName, extension);
    (warnings.length || workbook && convertedSource(workbook)) && name.toLowerCase() === core.fileName.toLowerCase() && (name = core.ctx.t("Copy of {name}", { name })), downloadBytes(core.host.ownerDocument, bytes, name), format2 === "csv" && (workbook?.sheets.length ?? 0) > 1 && core.shell?.toast(core.ctx.t("Only the current sheet was saved as CSV."), "info");
  } finally {
    saving.delete(core);
  }
}
async function downloadBinaryCopy(core, requested) {
  let book = core.workbook, format2 = book?.format;
  if (!book || format2 !== "xls" && format2 !== "xlsb") return;
  let extension = binaryCopyExtension(core.fileName, book);
  if (!extension || extensionOf(requested) !== extension) return;
  let password = core.savePassword, edit = (format2 === "xlsb" || book.legacyVbaCopy) && core.vba.hasProjectChanges ? core.vba.binaryProjectEdit("excel") : void 0, changed = false, onChange = () => changed = true, available = () => !changed && book.format === format2 && core.workbook === book && binaryCopyExtension(core.fileName, book) === extension && (edit ? edit.current() && book.vba?.trusted && !hasDetachedVbaEdits(book) : !core.vba.hasProjectChanges) && core.savePassword === password && (format2 === "xlsb" ? !core.openedEncrypted || password !== void 0 : !core.openedEncrypted && password === void 0), refused = () => new Error(
    core.ctx.t(
      "These edits cannot be saved in the original {format} format. Save a converted copy and keep the original file.",
      { format: `.${extension}` }
    )
  );
  if (!available()) throw refused();
  saving.add(core);
  try {
    let question = format2 === "xls" ? core.ctx.t(
      edit ? "Save an {format} copy with the edited VBA project and supported cell values? Changed text loses rich formatting. Recalculate formulas in Excel." : "Save an {format} copy with the original macros and supported cell values? Changed text loses rich formatting. Recalculate formulas in Excel.",
      { format: `.${extension}` }
    ) : edit ? core.ctx.t(
      "Save an .xlsb copy with the edited VBA project and supported edits to cells and workbook settings? Recalculate formulas in Excel."
    ) : core.ctx.t(
      "Save an .xlsb copy with the original macros and supported edits to cells and workbook settings? Recalculate formulas in Excel."
    );
    if (!await confirmCopy(core, question) || !available() || commitDraft(core) !== book || !available()) return;
    core.host.addEventListener("workbook-change", onChange);
    let { saveWorkbook } = await import('ooxml-core/xlsx/load');
    if (!available()) throw refused();
    let bytes = await saveWorkbook(book, format2, {
      ...password !== void 0 && { password },
      ...edit && (format2 === "xls" ? { xlsProject: edit.project } : { xlsbProject: edit.project })
    }).catch(() => {
      throw refused();
    });
    if (!available()) throw refused();
    let name = withExtension(requested, extension);
    name.toLowerCase() === core.fileName.toLowerCase() && (name = core.ctx.t("Copy of {name}", { name })), downloadBytes(core.host.ownerDocument, bytes, name);
  } finally {
    core.host.removeEventListener("workbook-change", onChange), saving.delete(core);
  }
}
function downloadWorkbook(core, chrome, name) {
  return saveDownload(core, chrome, name ? "saveAs" : "save", name, true);
}
async function saveDownload(core, chrome, reason2 = "save", requestedName = core.fileName, directDownload = false) {
  if (isSaving(core)) return;
  if (reason2 === "saveAs" && extensionOf(requestedName) === binaryCopyExtension(core.fileName, core.workbook))
    return downloadBinaryCopy(core, requestedName);
  let acknowledge, workbook = core.workbook, file = core.fileGeneration, sameFile = () => core.fileGeneration === file, source = workbook && openedFormat(workbook), packageKind = !directDownload && reason2 === "saveAs" ? saveAsPackageKind(requestedName) : void 0, format2 = reason2 === "saveAs" ? saveFormat(requestedName) : currentSaveFormat(core), flat = reason2 === "saveAs" && format2 === "ods" && extensionOf(requestedName) === "fods", copyMessage = (text3) => flat ? text3.replaceAll(".ods", ".fods") : text3, warnings = copyWarnings(core, format2), copyOnly = warnings.length > 0, name = requestedName, storage = directDownload || core.customization.commands.has("file.save") ? void 0 : core.fileStorage ?? core.storage, edited = false, changed = () => edited = true, finishSave, persisted = false;
  saving.add(core);
  try {
    if (copyOnly && (!await confirmCopy(core, copyMessage(copyPrompt(core, warnings, format2))) || core.workbook !== workbook))
      return;
    let basicCopy = !directDownload && reason2 === "saveAs" && format2 === "ods" && !flat && source === "ods" && workbook?.hasBasicCatalog ? await core.vba.chooseBasicCopy() : void 0;
    if (basicCopy === !1 || core.workbook !== workbook) return;
    basicCopy && (copyOnly = !0, checkCopyWarnings(core, format2, warnings));
    let committed = commitDraft(core);
    if (!directDownload && !copyOnly && format2 === "xlsx") {
      let finish = await core.vba.beginWorkbookSave(reason2 === "saveAs");
      if (finish === !1 || core.workbook !== workbook) return;
      finishSave = finish, checkCopyWarnings(core, format2, warnings);
    }
    acknowledge = core.recovery?.saveAcknowledgement(), chrome?.setSaveState("saving"), core.host.addEventListener("workbook-change", changed);
    let odsLoss = source === "ods" && !!committed.warnings.length, bytes = await serializeWorkbook(
      core,
      committed,
      flat ? "fods" : format2,
      packageKind,
      () => {
        odsLoss = !0;
      },
      basicCopy?.basicModules
    );
    if (!sameFile()) return;
    if (basicCopy && !basicCopy.current()) {
      chrome?.setSaveState(core.dirty.dirty ? "dirty" : "saved");
      return;
    }
    if (checkCopyWarnings(core, format2, warnings), format2 === "ods" && !copyOnly && odsLoss) {
      let confirmed = await confirmCopy(
        core,
        copyMessage(
          core.ctx.t(
            "Some workbook features cannot be preserved in .ods. Save a separate copy and keep the original open?"
          )
        )
      );
      if (!sameFile()) return;
      if (!confirmed) {
        chrome?.setSaveState(core.dirty.dirty ? "dirty" : "saved");
        return;
      }
      copyOnly = !0;
    }
    checkCopyWarnings(core, format2, warnings), copyOnly ||= flat;
    let extension = flat ? "fods" : outputExtensions.get(bytes) ?? savedExtension(core, format2, packageKind);
    name = withExtension(name, extension);
    let converted = convertedSource(committed);
    (copyOnly || converted) && name.toLowerCase() === core.fileName.toLowerCase() && (name = core.ctx.t("Copy of {name}", { name }));
    let writeReason = copyOnly || converted ? "saveAs" : documentSaveReason(core.fileName, name, reason2);
    if (storage) {
      let result = await saveToStorageResult(storage, bytes, {
        ...documentSaveMeta(name, writeReason, workbookMime(name)),
        ...copyOnly ? { keepOriginal: !0 } : {},
        onProgress: (progress) => {
          sameFile() && chrome?.setSaveState(
            "saving",
            saveProgressLabel(progress, (text3) => core.ctx.t(text3))
          );
        }
      });
      name = result.fileName, copyOnly ||= result.keepOriginal;
    } else downloadBytes(core.host.ownerDocument, bytes, name);
    persisted = !0;
    let shown3 = sameFile() && !copyOnly ? core.workbook : void 0;
    if (shown3 && !directDownload && rememberSaveFormat(shown3, format2), shown3 && packageKind && (extension === "xlsx" || extension === "xlsm" || extension === "xltx" || extension === "xltm" || extension === "xlam") && changePackageFormat(shown3, extension), shown3 && !directDownload && name !== core.fileName) {
      core.fileName = name, chrome?.fileNameChanged();
      let saved = saveFormat(name), extension2 = extensionOf(name);
      (extension2 === "xlsx" || extension2 === "ods") && (source === "xls" || source === "xlsb" || source === "csv" || source === "ods" && saved === "ods") && core.shell?.toast(
        core.ctx.t(
          saved === "ods" ? "Saved as an OpenDocument Spreadsheet (.ods): {name}. Some features of the original format may differ." : "Saved as an Excel Workbook (.xlsx): {name}. Some features of the original format may differ.",
          { name }
        ),
        "info"
      );
    }
  } catch (error) {
    throw sameFile() && chrome?.setSaveState(core.dirty.dirty ? "dirty" : "saved"), error;
  } finally {
    try {
      finishSave && core.workbook === workbook && await finishSave(persisted);
    } finally {
      core.host.removeEventListener("workbook-change", changed), saving.delete(core);
    }
  }
  if (sameFile()) {
    if (copyOnly || directDownload) {
      chrome?.setSaveState(core.dirty.dirty ? "dirty" : "saved");
      return;
    }
    if (edited) return chrome?.setSaveState("dirty");
    acknowledge?.(name), core.dirty.set(false), chrome?.setSaveState(storage ? "saved" : "saved-local");
  }
}
var FILE_COMMAND_IDS = {
  new: "file.new",
  open: "file.open",
  save: "file.save",
  saveAs: "file.save-as",
  export: "file.export",
  exportCsv: "file.export-csv",
  print: "file.print",
  share: "file.share",
  close: "file.close"
};
async function runFileCommand(core, command, fileName, options = {}) {
  if (core.customization.commands.has(FILE_COMMAND_IDS[command]) || (command === "save" || command === "saveAs") && saving.has(core) || !announceFileCommand(core.host, command, fileName)) return;
  let { chrome } = options;
  try {
    switch (command) {
      case "new":
        return core.dirty.dirty && !await confirmDiscard(core, "Discard unsaved changes and start a new workbook?") ? void 0 : newInto(core, chrome);
      case "open": {
        if (core.dirty.dirty && !await confirmDiscard(core, "Discard unsaved changes and open another workbook?"))
          return;
        let storage = core.storage, file = storage?.open ? await storage.open().then((opened) => opened && { bytes: opened.bytes, name: opened.fileName }) : await pickFile(core.host.shadowRoot ?? core.host);
        file && await loadInto(core, file.bytes, file.name, chrome);
        return;
      }
      case "save":
        return await saveDownload(core, chrome);
      case "saveAs": {
        let name = (fileName ?? "").trim();
        return name ? await saveDownload(core, chrome, "saveAs", name) : options.openBackstage?.("saveAs");
      }
      case "export":
        return await exportFile(core, fileName, "xlsx");
      case "exportCsv":
        return await exportFile(core, fileName, "csv");
      case "share":
        return options.openShare?.();
      case "close": {
        let closing = core.workbook;
        if (!await core.vba.beforeWorkbookClose() || core.workbook !== closing || core.dirty.dirty && !await confirmDiscard(core, "Discard unsaved changes and close this workbook?") || core.workbook !== closing) return;
        core.loadGeneration++, core.setWorkbook(void 0), core.fileName = DEFAULT_FILE_NAME, chrome?.fileNameChanged(), chrome?.setSaveState("saved"), core.requestRender();
        return;
      }
      case "print":
        return core.workbook ? printWorkbook(
          core.host.ownerDocument,
          core.workbook,
          core.activeSheet,
          core.fileName,
          await core.hostFonts.printFonts()
        ) : void 0;
    }
  } catch (cause) {
    reportError(core, cause);
  }
}

// src/xlsx/keyboard.ts
var SHORTCUTS = [
  { keys: ["Mod+S"], label: "Save", command: "file.save", global: true },
  { keys: ["Mod+O"], label: "Open", command: "file.open", global: true },
  { keys: ["Mod+N"], label: "New workbook", command: "file.new", global: true },
  { keys: ["Mod+P"], label: "Print", command: "file.print", global: true },
  { keys: ["Mod+F"], label: "Find", command: "home.find" },
  { keys: ["Mod+H"], label: "Replace", command: "home.replace" },
  { keys: ["Mod+G", "F5"], label: "Go To", command: "home.go-to" },
  { keys: ["Mod+Z"], label: "Undo", command: "edit.undo" },
  { keys: ["Mod+Y", "Mod+Shift+Z"], label: "Redo", command: "edit.redo" },
  { keys: ["Mod+Alt+V"], label: "Paste Special", command: "home.paste-special" },
  { keys: ["Mod+1"], label: "Format Cells", command: "format.cells" },
  { keys: ["Mod+B", "Mod+2"], label: "Bold", command: "home.bold" },
  { keys: ["Mod+I", "Mod+3"], label: "Italic", command: "home.italic" },
  { keys: ["Mod+U", "Mod+4"], label: "Underline", command: "home.underline" },
  { keys: ["Mod+5"], label: "Strikethrough", command: "home.strikethrough" },
  {
    keys: ["Mod+Shift+~", "Mod+Shift+code:Backquote"],
    label: "General number format",
    command: "home.format-general"
  },
  {
    keys: ["Mod+Shift+$", "Mod+Shift+code:Digit4"],
    label: "Currency format",
    command: "home.format-currency"
  },
  {
    keys: ["Mod+Shift+%", "Mod+Shift+code:Digit5"],
    label: "Percentage format",
    command: "home.format-percent"
  },
  {
    keys: ["Mod+Shift+^", "Mod+Shift+code:Digit6"],
    label: "Scientific format",
    command: "home.format-scientific"
  },
  {
    keys: ["Mod+Shift+#", "Mod+Shift+code:Digit3"],
    label: "Date format",
    command: "home.format-date"
  },
  {
    keys: ["Mod+Shift+@", "Mod+Shift+code:Digit2"],
    label: "Time format",
    command: "home.format-time"
  },
  {
    keys: ["Mod+Shift+!", "Mod+Shift+code:Digit1"],
    label: "Number format",
    command: "home.format-number"
  },
  { keys: ["Mod+;"], label: "Insert the current date", command: "edit.insert-date" },
  {
    keys: ["Mod+Shift+:", "Mod+Shift+;"],
    label: "Insert the current time",
    command: "edit.insert-time"
  },
  {
    keys: ["Mod+`", "Mod+code:Backquote"],
    label: "Show Formulas",
    command: "formulas.show-formulas"
  },
  { keys: ["Alt+="], label: "AutoSum", command: "home.autosum" },
  { keys: ["Mod+ "], label: "Select the entire column", command: "edit.select-column" },
  { keys: ["Shift+ "], label: "Select the entire row", command: "edit.select-row" },
  { keys: ["Mod+PageUp"], label: "Previous sheet", command: "sheet.previous" },
  { keys: ["Mod+PageDown"], label: "Next sheet", command: "sheet.next" },
  { keys: ["Mod+Shift+L"], label: "Filter", command: "data.filter" },
  { keys: ["Mod+E"], label: "Flash Fill", command: "data.flash-fill" },
  { keys: ["Mod+T", "Mod+L"], label: "Create a table", command: "insert.table" },
  { keys: ["Mod+K"], label: "Insert link", command: "insert.link" },
  { keys: ["Shift+F2"], label: "New comment", command: "review.new-comment" },
  { keys: ["F7"], label: "Spelling", command: "review.spelling" },
  { keys: ["Shift+F7"], label: "Thesaurus", command: "review.thesaurus" },
  { keys: ["Mod+-"], label: "Delete cells", command: "cells.delete" },
  { keys: ["Mod+Shift++", "Mod++", "Mod+Shift+="], label: "Insert cells", command: "cells.insert" },
  { keys: ["F9"], label: "Calculate Now", command: "formulas.calculate-now" },
  { keys: ["F6"], label: "Move to the next region", action: "next-region", global: true },
  {
    keys: ["Shift+F6"],
    label: "Move to the previous region",
    action: "previous-region",
    global: true
  },
  { keys: ["F10", "Alt"], label: "Show KeyTips", action: "keytips", global: true },
  { keys: ["Shift+F10", "ContextMenu"], label: "Open the context menu", action: "context-menu" },
  { keys: ["Mod+/", "F1"], label: "Keyboard shortcuts", action: "help", global: true }
];
function parse(spec) {
  let parts = spec.split("+"), key = parts.pop() ?? "";
  key === "" && spec.endsWith("+") && (key = "+");
  let modifiers = new Set(parts.map((part) => part.toLowerCase()).filter(Boolean)), code = key.startsWith("code:") ? key.slice(5) : void 0;
  return {
    mod: modifiers.has("mod"),
    shift: modifiers.has("shift"),
    alt: modifiers.has("alt"),
    key: code ? "" : key.toLowerCase(),
    code,
    tap: key === "Alt" && !modifiers.size
  };
}
function isMacPlatform() {
  if (typeof navigator > "u") return false;
  let data = navigator.userAgentData;
  return /mac|iphone|ipad|ipod/i.test(data?.platform ?? navigator.platform ?? "");
}
function matchesKeys(event, spec, mac) {
  let wanted = parse(spec);
  if (wanted.tap) return false;
  let mod = mac ? event.metaKey : event.ctrlKey, foreign = mac ? event.ctrlKey : event.metaKey;
  return mod !== wanted.mod || foreign || event.altKey !== wanted.alt || event.shiftKey !== wanted.shift ? false : wanted.code ? event.code === wanted.code : event.key.toLowerCase() === wanted.key;
}
var DISPLAY = {
  " ": "Space",
  escape: "Esc",
  contextmenu: "Menu",
  pageup: "PgUp",
  pagedown: "PgDn"
};
function formatKeys(spec, mac) {
  let parsed = parse(spec), key = parsed.code ?? (spec.endsWith("+") ? "+" : spec.split("+").pop() ?? "");
  return [
    parsed.mod ? mac ? "Cmd" : "Ctrl" : "",
    parsed.alt ? mac ? "Option" : "Alt" : "",
    parsed.shift ? "Shift" : "",
    DISPLAY[key.toLowerCase()] ?? (key.length === 1 ? key.toUpperCase() : key)
  ].filter(Boolean).join("+");
}
var displayKeys = (shortcut, mac) => shortcut.keys.filter((spec) => !spec.includes("code:")).map((spec) => formatKeys(spec, mac));
function findShortcut(event, mac) {
  return SHORTCUTS.find((shortcut) => shortcut.keys.some((spec) => matchesKeys(event, spec, mac)));
}
function inTextField(event) {
  let target52 = event.composedPath()[0];
  return !(target52 instanceof Element) || target52.closest(".xve-grid-host") ? false : target52.matches(
    'input:not([type="checkbox"]):not([type="radio"]):not([type="range"]), textarea, select, [contenteditable=""], [contenteditable="true"]'
  );
}
function installKeyboard(ctx, actions) {
  let host = ctx.host, mac = isMacPlatform(), altPending = false, onKeyDown = (event) => {
    if (altPending = event.key === "Alt" && !event.ctrlKey && !event.metaKey && !event.shiftKey, event.defaultPrevented || event.isComposing) return;
    let shortcut = findShortcut(event, mac);
    !shortcut || (inTextField(event) || (ctx.grid()?.isEditing() ?? false)) && !shortcut.global || (event.preventDefault(), shortcut.action ? actions(shortcut.action) : shortcut.command && ctx.commands.run(shortcut.command, shortcut.arg));
  }, onKeyUp = (event) => {
    let tapped = altPending && event.key === "Alt";
    altPending = false, tapped && !mac && (event.preventDefault(), actions("keytips"));
  };
  return host.addEventListener("keydown", onKeyDown), host.addEventListener("keyup", onKeyUp), () => {
    host.removeEventListener("keydown", onKeyDown), host.removeEventListener("keyup", onKeyUp);
  };
}
var FORMATS = { date: "m/d/yyyy", time: "h:mm AM/PM" };
function nowSerial(kind, now = /* @__PURE__ */ new Date()) {
  let wall = new Date(
    Date.UTC(now.getFullYear(), now.getMonth(), now.getDate(), now.getHours(), now.getMinutes())
  ), serial2 = dateToSerial(wall);
  return kind === "date" ? Math.floor(serial2) : serial2 - Math.floor(serial2);
}
function insertNow(ctx, kind) {
  let t = target(ctx);
  if (!t) return;
  let serial2 = nowSerial(kind), field2 = ctx.root.activeElement;
  if (ctx.grid()?.isEditing() && field2 instanceof HTMLTextAreaElement) {
    let text3 = formatValue(serial2, FORMATS[kind], { date1904: t.workbook.date1904 }).text;
    field2.setRangeText(text3, field2.selectionStart, field2.selectionEnd, "end"), field2.dispatchEvent(new Event("input", { bubbles: true }));
    return;
  }
  let { row: row2, col } = t.active, current = activeStyle(ctx)?.numFmt ?? "General";
  t.session.batch(kind === "date" ? "Insert date" : "Insert time", () => {
    t.session.setCellValue(t.sheet, row2, col, serial2), isDateFormat(current) || t.session.applyStyle(t.sheet, [{ start: t.active, end: t.active }], {
      numFmt: FORMATS[kind]
    });
  });
}
function insertNowCommands() {
  return ["date", "time"].map(
    (kind) => editing({
      id: `edit.insert-${kind}`,
      label: kind === "date" ? "Insert the current date" : "Insert the current time",
      shortcut: kind === "date" ? "Ctrl+;" : "Ctrl+Shift+;",
      run: (ctx) => insertNow(ctx, kind)
    })
  );
}
var HORIZONTAL = [
  ["general", "General"],
  ["left", "Left (Indent)"],
  ["center", "Center"],
  ["right", "Right (Indent)"],
  ["fill", "Fill"],
  ["justify", "Justify"],
  ["centerContinuous", "Center Across Selection"],
  ["distributed", "Distributed (Indent)"]
], VERTICAL = [
  ["top", "Top"],
  ["center", "Center"],
  ["bottom", "Bottom"],
  ["justify", "Justify"],
  ["distributed", "Distributed"]
], DIRECTIONS = [
  ["0", "Context"],
  ["1", "Left-to-Right"],
  ["2", "Right-to-Left"]
], rotationToDegrees = (r) => r > 90 && r <= 180 ? 90 - r : r === 255 ? 0 : r, degreesToRotation = (d) => d < 0 ? 90 - d : d;
function alignmentTab(init) {
  let { ctx } = init, a = init.style.alignment ?? {}, changed = /* @__PURE__ */ new Set(), mark = (key) => () => changed.add(key), horizontal = select(ctx, HORIZONTAL, a.horizontal ?? "general"), vertical = select(ctx, VERTICAL, a.vertical ?? "bottom"), indent = numberInput(ctx, a.indent ?? 0, 0, 250), degrees = numberInput(ctx, rotationToDegrees(a.textRotation ?? 0), -90, 90), vertText = checkbox(ctx, "Vertical text", a.textRotation === 255), wrap = checkbox(ctx, "Wrap text", !!a.wrapText), shrink = checkbox(ctx, "Shrink to fit", !!a.shrinkToFit), t = init.target, merged = !!t && t.ws.merges.some((m) => t.ranges.some((r) => rangesIntersect(m, r))), merge = checkbox(ctx, "Merge cells", merged), direction = select(ctx, DIRECTIONS, String(a.readingOrder ?? 0));
  horizontal.addEventListener("change", mark("horizontal")), vertical.addEventListener("change", mark("vertical")), indent.addEventListener("input", mark("indent")), degrees.addEventListener("input", () => {
    changed.add("textRotation"), vertText.input.checked = false;
  }), vertText.input.addEventListener("change", mark("textRotation")), wrap.input.addEventListener("change", mark("wrapText")), shrink.input.addEventListener("change", mark("shrinkToFit")), merge.input.addEventListener("change", mark("merge")), direction.addEventListener("change", mark("readingOrder")), t || (merge.input.disabled = true);
  let panel3 = el(ctx, "div");
  panel3.append(
    row(
      ctx,
      fieldset(
        ctx,
        "Text alignment",
        field(ctx, "Horizontal:", horizontal),
        field(ctx, "Vertical:", vertical),
        field(ctx, "Indent:", indent)
      ),
      fieldset(ctx, "Orientation", field(ctx, "Degrees", degrees), vertText.wrapper)
    ),
    fieldset(ctx, "Text control", wrap.wrapper, shrink.wrapper, merge.wrapper),
    fieldset(ctx, "Right-to-left", field(ctx, "Text direction:", direction))
  );
  let patch = () => {
    let out = {};
    if (changed.has("horizontal") && (out.horizontal = horizontal.value === "general" ? UNSET : horizontal.value), changed.has("vertical") && (out.vertical = vertical.value === "bottom" ? UNSET : vertical.value), changed.has("indent")) {
      let n = Math.max(0, Math.min(250, Math.round(Number(indent.value) || 0)));
      out.indent = n || UNSET;
    }
    if (changed.has("textRotation")) {
      let d = Math.max(-90, Math.min(90, Math.round(Number(degrees.value) || 0)));
      out.textRotation = vertText.input.checked ? 255 : degreesToRotation(d) || UNSET;
    }
    return changed.has("wrapText") && (out.wrapText = wrap.input.checked || UNSET), changed.has("shrinkToFit") && (out.shrinkToFit = shrink.input.checked || UNSET), changed.has("readingOrder") && (out.readingOrder = Number(direction.value) || UNSET), out;
  };
  return {
    id: "alignment",
    label: "Alignment",
    panel: panel3,
    dirty: () => changed.size > 0,
    patch: () => {
      let alignment = patch();
      return Object.keys(alignment).length ? { alignment } : {};
    },
    apply: (target52) => {
      if (!(!changed.has("merge") || merge.input.checked === merged))
        for (let range2 of target52.ranges)
          merge.input.checked ? target52.session.merge(target52.sheet, range2, "merge") : target52.session.unmerge(target52.sheet, range2);
    },
    focus: () => horizontal.focus()
  };
}

// src/xlsx/dialogs/format-cells/color-swatches.ts
function swatchGrid(ctx, label, noneLabel, initial, onChange) {
  let theme = ctx.workbook()?.theme ?? { colors: [], majorFont: "", minorFont: "" }, grid = excelColorGrid(ctx.host.ownerDocument, theme, ctx.t, {
    noneLabel,
    label: ctx.t(label),
    moreLabel: "More Colors..."
  });
  grid.classList.add("xve-swatch-picker");
  let current = initial, paint = () => {
    grid.value = excelGridValue(current, theme);
  }, draft = { color: current }, write = (patch) => {
    draft = { ...draft, ...patch }, current = draft.color, paint(), onChange?.(current);
  }, control = createLiveColorInput({
    read: () => ({ key: label, color: excelGridValue(current, theme), value: draft }),
    lookup: () => draft,
    patch: (_value, hex2) => ({ color: { rgb: `FF${hex2.slice(1).toUpperCase()}` } }),
    preview: write,
    commit: write,
    remember: () => {
    }
  }), input = ctx.host.ownerDocument.createElement("input");
  input.type = "color", input.hidden = true, input.setAttribute("aria-label", ctx.t(label));
  for (let name of ["input", "change", "blur"])
    input.addEventListener(name, (event) => handleLiveColorEvent(control, event));
  return grid.append(input), grid.addEventListener("office-color-more", () => {
    let color = excelGridValue(current, theme);
    input.value = /^#[\da-f]{6}$/i.test(color) ? color : "#000000", input.click();
  }), grid.addEventListener("office-color-pick", (event) => {
    event.stopPropagation(), current = pickedExcelColor(event.detail, true), draft = { color: current }, paint(), onChange?.(current);
  }), paint(), {
    element: grid,
    value: () => current,
    set(color) {
      current = color, draft = { color }, paint();
    },
    focus: () => grid.focus()
  };
}

// src/xlsx/dialogs/format-cells/border-tab.ts
var OUTER = ["top", "bottom", "left", "right"], LINE_STYLES = [
  ["none", "None", "none"],
  ["hair", "Hair", "1px dotted"],
  ["dotted", "Dotted", "1px dotted"],
  ["dashDotDot", "Dash Dot Dot", "1px dotted"],
  ["dashDot", "Dash Dot", "1px dashed"],
  ["dashed", "Dashed", "1px dashed"],
  ["thin", "Thin", "1px solid"],
  ["mediumDashDotDot", "Medium Dash Dot Dot", "2px dotted"],
  ["slantDashDot", "Slanted Dash Dot", "2px dashed"],
  ["mediumDashDot", "Medium Dash Dot", "2px dashed"],
  ["mediumDashed", "Medium Dashed", "2px dashed"],
  ["medium", "Medium", "2px solid"],
  ["thick", "Thick", "3px solid"],
  ["double", "Double", "3px double"]
], EDGES = [
  ["top", "Top Border"],
  ["insideH", "Inside Horizontal Border"],
  ["bottom", "Bottom Border"],
  ["diagonalUp", "Diagonal Up Border"],
  ["left", "Left Border"],
  ["insideV", "Inside Vertical Border"],
  ["right", "Right Border"],
  ["diagonalDown", "Diagonal Down Border"]
], cssOf = (style2) => LINE_STYLES.find(([s]) => s === style2)?.[2] ?? "1px solid";
function borderTab(init) {
  let { ctx } = init, b = init.style.border, theme = ctx.workbook()?.theme ?? { colors: [], majorFont: "", minorFont: "" }, edges = {
    top: b.top ?? null,
    bottom: b.bottom ?? null,
    left: b.left ?? null,
    right: b.right ?? null
  };
  b.diagonalUp && b.diagonal && (edges.diagonalUp = b.diagonal), b.diagonalDown && b.diagonal && (edges.diagonalDown = b.diagonal);
  let changed = /* @__PURE__ */ new Set(), cleared = false, lineStyle = "thin", color = swatchGrid(ctx, "Color:", "Automatic", void 0), current = () => {
    if (lineStyle === "none") return null;
    let c = color.value();
    return c ? { style: lineStyle, color: c } : { style: lineStyle };
  }, styleButtons = el(ctx, "div", "xve-line-styles");
  styleButtons.setAttribute("role", "radiogroup"), styleButtons.setAttribute("aria-label", ctx.t("Style:"));
  let styleList = [];
  for (let [value, label, css3] of LINE_STYLES) {
    let button5 = el(ctx, "button", "xve-btn xve-line-style");
    button5.type = "button", button5.setAttribute("role", "radio"), button5.setAttribute("aria-label", ctx.t(label)), button5.dataset.style = value;
    let line = el(ctx, "span");
    line.style.display = "inline-block", line.style.width = "48px", value === "none" ? line.textContent = ctx.t(label) : line.style.borderTop = `${css3} currentColor`, button5.append(line), button5.addEventListener("click", () => {
      lineStyle = value, paintStyles();
    }), styleList.push(button5), styleButtons.append(button5);
  }
  let paintStyles = () => {
    for (let button5 of styleList)
      button5.setAttribute("aria-checked", String(button5.dataset.style === lineStyle));
  }, preview = el(ctx, "div", "xve-border-preview");
  preview.dataset.preview = "";
  let insideH = el(ctx, "div"), insideV = el(ctx, "div"), svgNs = "http://www.w3.org/2000/svg", diag = ctx.host.ownerDocument.createElementNS(svgNs, "svg");
  diag.setAttribute("viewBox", "0 0 120 80"), diag.setAttribute("style", "position:absolute;inset:0;width:100%;height:100%"), Object.assign(insideH.style, { position: "absolute", left: "0", right: "0", top: "50%" }), Object.assign(insideV.style, { position: "absolute", top: "0", bottom: "0", left: "50%" }), preview.append(insideH, insideV, diag);
  let edgeButtons = /* @__PURE__ */ new Map(), css2 = (edge2) => edge2 ? `${cssOf(edge2.style)} ${resolveColor(edge2.color, theme, "#000000") ?? "#000000"}` : "none", paint = () => {
    for (let side of OUTER) preview.style.setProperty(`border-${side}`, css2(edges[side]));
    insideH.style.borderTop = css2(edges.insideH), insideV.style.borderLeft = css2(edges.insideV), diag.replaceChildren();
    for (let [id, y1, y2] of [
      ["diagonalUp", 80, 0],
      ["diagonalDown", 0, 80]
    ]) {
      let edge2 = edges[id];
      if (!edge2) continue;
      let line = ctx.host.ownerDocument.createElementNS(svgNs, "line");
      for (let [k, v] of Object.entries({
        x1: 0,
        y1,
        x2: 120,
        y2,
        stroke: resolveColor(edge2.color, theme, "#000000") ?? "#000000"
      }))
        line.setAttribute(k, String(v));
      diag.append(line);
    }
    for (let [id, button5] of edgeButtons)
      button5.setAttribute("aria-pressed", String(!!edges[id]));
  }, set = (ids, edge2) => {
    for (let id of ids)
      edges[id] = edge2, changed.add(id);
    paint();
  }, inner = !init.dxf, edgeRow = el(ctx, "div", "xve-row");
  for (let [id, label] of EDGES) {
    if (!inner && !OUTER.includes(id)) continue;
    let button5 = el(ctx, "button", "xve-btn");
    button5.type = "button", button5.textContent = ctx.t(label), button5.addEventListener("click", () => set([id], edges[id] ? null : current())), edgeButtons.set(id, button5), edgeRow.append(button5);
  }
  let presetButton = (label, run) => {
    let button5 = el(ctx, "button", "xve-btn");
    return button5.dataset.preset = label.toLowerCase(), button5.type = "button", button5.textContent = ctx.t(label), button5.addEventListener("click", run), button5;
  }, presets2 = el(ctx, "div", "xve-row");
  presets2.append(
    presetButton("None", () => {
      for (let id of edgeButtons.keys()) edges[id] = null;
      if (changed.clear(), cleared = true, init.dxf) for (let id of OUTER) changed.add(id);
      paint();
    }),
    presetButton("Outline", () => set(OUTER, current()))
  ), inner && presets2.append(presetButton("Inside", () => set(["insideH", "insideV"], current()))), paintStyles(), paint();
  let panel3 = el(ctx, "div");
  return panel3.append(
    row(ctx, fieldset(ctx, "Line", styleButtons), fieldset(ctx, "Color:", color.element)),
    fieldset(ctx, "Presets", presets2),
    fieldset(ctx, "Border", edgeRow, preview)
  ), {
    id: "border",
    label: "Border",
    panel: panel3,
    dirty: () => cleared || changed.size > 0,
    apply: (t) => {
      for (let r of t.ranges) applyBorders(t, r, edges, changed, cleared);
    },
    toDxf: (dxf) => {
      let next = { ...dxf.border };
      for (let side of OUTER) {
        if (!changed.has(side)) continue;
        let edge2 = edges[side];
        edge2 ? next[side] = edge2 : delete next[side];
      }
      Object.keys(next).length ? dxf.border = next : delete dxf.border;
    },
    focus: () => styleList[0]?.focus()
  };
}
var band = (r, rows, cols) => ({
  start: { row: rows[0], col: cols[0] },
  end: { row: rows[1], col: cols[1] }
});
function applyBorders(t, r, edges, changed, cleared) {
  let { session, sheet } = t, clear = (range2, border) => session.applyStyle(sheet, [range2], { border }), { start, end } = r;
  cleared && session.setBorders(sheet, r, "none");
  for (let id of ["top", "bottom", "left", "right", "insideH", "insideV"]) {
    if (!changed.has(id)) continue;
    let edge2 = edges[id];
    if (edge2) {
      session.setBorders(sheet, r, id, edge2);
      continue;
    }
    id === "top" && clear(band(r, [start.row, start.row], [start.col, end.col]), { top: UNSET }), id === "bottom" && clear(band(r, [end.row, end.row], [start.col, end.col]), { bottom: UNSET }), id === "left" && clear(band(r, [start.row, end.row], [start.col, start.col]), { left: UNSET }), id === "right" && clear(band(r, [start.row, end.row], [end.col, end.col]), { right: UNSET }), id === "insideH" && end.row > start.row && (clear(band(r, [start.row + 1, end.row], [start.col, end.col]), { top: UNSET }), clear(band(r, [start.row, end.row - 1], [start.col, end.col]), { bottom: UNSET })), id === "insideV" && end.col > start.col && (clear(band(r, [start.row, end.row], [start.col + 1, end.col]), { left: UNSET }), clear(band(r, [start.row, end.row], [start.col, end.col - 1]), { right: UNSET }));
  }
  if (changed.has("diagonalUp") || changed.has("diagonalDown")) {
    let up = edges.diagonalUp, down = edges.diagonalDown, diagonal = up ?? down;
    session.applyStyle(sheet, [r], {
      border: {
        diagonal: diagonal ?? UNSET,
        diagonalUp: up ? true : UNSET,
        diagonalDown: down ? true : UNSET
      }
    });
  }
}
var PATTERNS = [
  ["none", "None"],
  ["solid", "Solid"],
  ["darkGray", "75% Gray"],
  ["mediumGray", "50% Gray"],
  ["lightGray", "25% Gray"],
  ["gray125", "12.5% Gray"],
  ["gray0625", "6.25% Gray"],
  ["darkHorizontal", "Horizontal Stripe"],
  ["darkVertical", "Vertical Stripe"],
  ["darkDown", "Reverse Diagonal Stripe"],
  ["darkUp", "Diagonal Stripe"],
  ["darkGrid", "Diagonal Crosshatch"],
  ["darkTrellis", "Thick Diagonal Crosshatch"],
  ["lightHorizontal", "Thin Horizontal Stripe"],
  ["lightVertical", "Thin Vertical Stripe"],
  ["lightDown", "Thin Reverse Diagonal Stripe"],
  ["lightUp", "Thin Diagonal Stripe"],
  ["lightGrid", "Thin Horizontal Crosshatch"],
  ["lightTrellis", "Thin Diagonal Crosshatch"]
];
function readFill(fill, dxf) {
  if (fill.type !== "pattern" || fill.pattern === "none") return { pattern: "none" };
  if (fill.pattern === "solid") {
    let background = dxf ? fill.bgColor ?? fill.fgColor : fill.fgColor ?? fill.bgColor;
    return background ? { background, pattern: "none" } : { pattern: "none" };
  }
  let out = {
    pattern: fill.pattern
  };
  return fill.bgColor && (out.background = fill.bgColor), fill.fgColor && (out.patternColor = fill.fgColor), out;
}
function buildFill(background, patternColor, pattern, dxf) {
  if (pattern === "none" || pattern === "solid") {
    let color = background ?? (pattern === "solid" ? patternColor : void 0);
    return color ? dxf ? { type: "pattern", pattern: "solid", bgColor: color } : { type: "pattern", pattern: "solid", fgColor: color } : { type: "pattern", pattern: "none" };
  }
  let fill = { type: "pattern", pattern, fgColor: patternColor ?? { indexed: 64 } };
  return background && (fill.bgColor = background), fill;
}
function fillTab(init) {
  let { ctx } = init, theme = ctx.workbook()?.theme ?? { colors: [], majorFont: "", minorFont: "" }, start = readFill(init.style.fill, init.dxf), dirty = false, mark = () => {
    dirty = true, paint();
  }, background = swatchGrid(ctx, "Background Color:", "No Color", start.background, mark), patternColor = swatchGrid(ctx, "Pattern Color:", "Automatic", start.patternColor, mark), pattern = select(ctx, PATTERNS, start.pattern);
  pattern.addEventListener("change", mark);
  let sample = el(ctx, "div", "xve-sample");
  sample.dataset.sample = "", sample.dataset.fillPreview = "";
  let paint = () => {
    let bg = resolveColor(background.value(), theme) ?? "#ffffff", fg = resolveColor(patternColor.value(), theme) ?? "#000000", p = pattern.value;
    sample.style.background = p === "none" || p === "solid" ? bg : `repeating-linear-gradient(45deg, ${fg} 0 2px, ${bg} 2px 5px)`;
  };
  paint();
  let current = () => buildFill(background.value(), patternColor.value(), pattern.value, init.dxf), panel3 = el(ctx, "div");
  return panel3.append(
    row(
      ctx,
      fieldset(ctx, "Background Color:", background.element),
      fieldset(ctx, "Pattern", field(ctx, "Pattern Style:", pattern), patternColor.element)
    ),
    fieldset(ctx, "Sample", sample)
  ), {
    id: "fill",
    label: "Fill",
    panel: panel3,
    dirty: () => dirty,
    patch: () => dirty ? { fill: current() } : {},
    toDxf: (dxf) => {
      let fill = current();
      fill.type === "pattern" && fill.pattern === "none" ? delete dxf.fill : dxf.fill = fill;
    },
    focus: () => background.element.querySelector("button")?.focus()
  };
}
var STYLES = [
  ["regular", "Regular"],
  ["italic", "Italic"],
  ["bold", "Bold"],
  ["boldItalic", "Bold Italic"]
], UNDERLINES = [
  ["none", "None"],
  ["single", "Single"],
  ["double", "Double"],
  ["singleAccounting", "Single Accounting"],
  ["doubleAccounting", "Double Accounting"]
];
function comboInput(init, value, values) {
  let input = textInput(init.ctx, value), list = el(init.ctx, "datalist");
  list.id = nextId("list");
  for (let v of values) {
    let option = el(init.ctx, "option");
    option.value = v, list.append(option);
  }
  return input.setAttribute("list", list.id), queueMicrotask(() => input.parentElement?.append(list)), input;
}
function fontTab(init) {
  let { ctx } = init, f = init.style.font, defaults = ctx.workbook()?.styles[0]?.font ?? {}, changed = /* @__PURE__ */ new Set(), mark = (key) => () => {
    changed.add(key), normal.input.checked = false, preview();
  }, name = comboInput(init, f.name ?? defaults.name ?? "Calibri", FONT_NAMES), style2 = select(
    ctx,
    STYLES,
    f.bold ? f.italic ? "boldItalic" : "bold" : f.italic ? "italic" : "regular"
  ), size = comboInput(init, String(f.size ?? defaults.size ?? 11), FONT_SIZES.map(String)), underline = select(ctx, UNDERLINES, f.underline ?? "none"), strike = checkbox(ctx, "Strikethrough", !!f.strike), superscript = checkbox(ctx, "Superscript", f.vertAlign === "superscript"), subscript = checkbox(ctx, "Subscript", f.vertAlign === "subscript"), normal = checkbox(ctx, "Normal font", false), color = swatchGrid(
    ctx,
    "Color:",
    "Automatic",
    ((c) => !c || c.auto || c.theme === 1 && !c.tint)(f.color) ? void 0 : f.color,
    () => mark("color")()
  ), sample = el(ctx, "div", "xve-sample");
  sample.dataset.fontPreview = "", sample.textContent = "AaBbCcYyZz";
  let preview = () => {
    let theme = ctx.workbook()?.theme ?? { colors: [], majorFont: "", minorFont: "" }, s = style2.value;
    sample.style.fontFamily = `"${name.value}"`, sample.style.fontSize = `${Math.min(36, Number(size.value) || 11)}pt`, sample.style.fontWeight = s.startsWith("bold") ? "bold" : "normal", sample.style.fontStyle = /italic/i.test(s) ? "italic" : "normal", sample.style.textDecorationLine = [underline.value !== "none" ? "underline" : "", strike.input.checked ? "line-through" : ""].join(" ").trim() || "none", sample.style.textDecorationStyle = /double/i.test(underline.value) ? "double" : "solid", sample.style.color = resolveColor(color.value(), theme) ?? "#000000", sample.style.verticalAlign = superscript.input.checked ? "super" : subscript.input.checked ? "sub" : "";
  };
  name.addEventListener("input", mark("name")), style2.addEventListener("change", mark("style")), size.addEventListener("input", mark("size")), underline.addEventListener("change", mark("underline")), strike.input.addEventListener("change", mark("strike")), superscript.input.addEventListener("change", () => {
    superscript.input.checked && (subscript.input.checked = false), mark("vertAlign")();
  }), subscript.input.addEventListener("change", () => {
    subscript.input.checked && (superscript.input.checked = false), mark("vertAlign")();
  }), normal.input.addEventListener("change", () => {
    if (normal.input.checked) {
      name.value = defaults.name ?? "Calibri", size.value = String(defaults.size ?? 11), style2.value = "regular", underline.value = "none", strike.input.checked = superscript.input.checked = subscript.input.checked = false, color.set(void 0);
      for (let key of ["name", "size", "style", "underline", "strike", "vertAlign", "color"])
        changed.add(key);
      preview();
    }
  }), preview();
  let top = init.dxf ? row(ctx, field(ctx, "Font style:", style2), field(ctx, "Underline:", underline)) : row(
    ctx,
    field(ctx, "Font:", name),
    field(ctx, "Font style:", style2),
    field(ctx, "Size:", size)
  );
  init.dxf || top.classList.add("xve-font-row");
  let panel3 = el(ctx, "div");
  panel3.append(
    top,
    ...init.dxf ? [] : [row(ctx, field(ctx, "Underline:", underline), normal.wrapper)],
    row(
      ctx,
      fieldset(ctx, "Color:", color.element),
      fieldset(ctx, "Effects", strike.wrapper, superscript.wrapper, subscript.wrapper)
    ),
    fieldset(ctx, "Preview", sample)
  );
  let changes = () => {
    let out = {}, s = style2.value;
    if (changed.has("name") && name.value.trim() && (out.name = name.value.trim(), out.scheme = UNSET), changed.has("size")) {
      let n = Number(size.value);
      Number.isFinite(n) && n >= 1 && n <= 409 && (out.size = Math.round(n * 2) / 2);
    }
    return changed.has("style") && (out.bold = s.startsWith("bold") || UNSET, out.italic = /italic/i.test(s) || UNSET), changed.has("underline") && (out.underline = underline.value === "none" ? UNSET : underline.value), changed.has("strike") && (out.strike = strike.input.checked || UNSET), changed.has("vertAlign") && (out.vertAlign = superscript.input.checked ? "superscript" : subscript.input.checked ? "subscript" : UNSET), changed.has("color") && (out.color = color.value() ?? (init.dxf ? UNSET : { theme: 1 })), out;
  };
  return {
    id: "font",
    label: "Font",
    panel: panel3,
    dirty: () => changed.size > 0,
    patch: () => changed.size ? { font: changes() } : {},
    toDxf: (dxf) => {
      let next = { ...dxf.font, ...changes() };
      for (let key of Object.keys(next))
        next[key] === void 0 && delete next[key];
      Object.keys(next).length ? dxf.font = next : delete dxf.font;
    },
    focus: () => (init.dxf ? style2 : name).focus()
  };
}
var NOTES = {
  general: "General format cells have no specific number format.",
  number: "Number is used for general display of numbers. Currency and Accounting offer specialized formatting for monetary value.",
  currency: "Currency formats are used for general monetary values. Use Accounting formats to align decimal points in a column.",
  accounting: "Accounting formats line up the currency symbols and decimal points in a column.",
  date: "Date formats display date and time serial numbers as date values.",
  time: "Time formats display date and time serial numbers as time values.",
  percentage: "Percentage formats multiply the cell value by 100 and display the result with a percent symbol.",
  text: "Text format cells are treated as text even when a number is in the cell.",
  special: "Special formats are useful for tracking list and database values.",
  custom: "Type the number format code, using one of the existing codes as a starting point."
}, LISTS = {
  date: DATE_CODES,
  time: TIME_CODES,
  fraction: FRACTION_CODES.map(([c]) => c),
  special: SPECIAL_CODES.map(([c]) => c)
}, SAMPLE_DATE = 40982.5625;
function format(value, code, date1904) {
  try {
    return formatValue(value, code, { date1904 });
  } catch {
    return { text: "" };
  }
}
function numberTab(init) {
  let { ctx } = init, detected = detectCategory(init.style.numFmt), requested = CATEGORIES.find(([id]) => id === init.props.category)?.[0], category = requested ?? detected.category, options = { ...detected.options }, dirty = false, ready = false;
  requested && requested !== detected.category && (dirty = true, options = { ...DEFAULT_OPTIONS, code: LISTS[requested]?.[0] ?? init.style.numFmt });
  let sampleValue = () => {
    let v = init.value;
    return typeof v == "number" ? v : category === "date" || category === "time" ? SAMPLE_DATE : category === "text" || category === "general" || category === "custom" ? v ?? "" : 1234.5;
  }, code = () => buildCode(category, options), sample = el(ctx, "div", "xve-sample");
  sample.setAttribute("aria-live", "polite"), sample.dataset.sample = "";
  let area = el(ctx, "div", "xve-number-options"), note = el(ctx, "p", "xve-note"), update2 = () => {
    let out = format(sampleValue(), code(), init.date1904);
    sample.textContent = out.text, sample.style.color = out.color ?? "";
  }, changed = () => {
    ready && (dirty = true), update2();
  }, decimalsField = () => {
    let input = numberInput(ctx, options.decimals, 0, 30);
    return input.addEventListener("input", () => {
      let n = Math.round(Number(input.value));
      Number.isFinite(n) && (options.decimals = Math.max(0, Math.min(30, n))), changed(), renderNegatives();
    }), field(ctx, "Decimal places:", input);
  }, negatives, renderNegatives = () => {
    if (!negatives) return;
    let base = buildCode(category, { ...options, negative: 0 }), codes = negativeCodes(base.split(";")[0] ?? base);
    negatives.setItems(codes.map((c, i) => [String(i), format(-1234.1, c, false).text])), negatives.select(String(options.negative)), negatives.element.querySelectorAll('[role="option"]').forEach((o, i) => {
      o.style.color = i % 2 ? "#c00000" : "";
    });
  }, codeList = (label, items2) => {
    let list = listBox(ctx, label, (v) => {
      options.code = v, changed();
    });
    return list.setItems(items2), items2.some(([v]) => v === options.code) || (options.code = items2[0]?.[0] ?? options.code), list.select(options.code), [text(ctx, label, "xve-field-label"), list.element];
  }, renderOptions = () => {
    let parts = [];
    if (negatives = void 0, ["number", "currency", "accounting", "percentage", "scientific"].includes(category) && parts.push(decimalsField()), category === "number") {
      let sep3 = checkbox(ctx, "Use 1000 Separator (,)", options.thousands);
      sep3.input.addEventListener("change", () => {
        options.thousands = sep3.input.checked, changed(), renderNegatives();
      }), parts.push(sep3.wrapper);
    }
    if (category === "currency" || category === "accounting") {
      let sym = select(
        ctx,
        SYMBOLS.map(([label], i) => [String(i), i ? label : ctx.t(label)]),
        String(options.symbol),
        true
      );
      sym.addEventListener("change", () => {
        options.symbol = Number(sym.value), changed(), renderNegatives();
      }), parts.push(field(ctx, "Symbol:", sym));
    }
    if ((category === "number" || category === "currency") && (negatives = listBox(ctx, "Negative numbers:", (v) => {
      options.negative = Number(v), changed();
    }), parts.push(text(ctx, "Negative numbers:", "xve-field-label"), negatives.element)), (category === "date" || category === "time") && parts.push(
      ...codeList(
        "Type:",
        (LISTS[category] ?? []).map((c) => [c, format(SAMPLE_DATE, c, false).text])
      )
    ), category === "fraction" && parts.push(
      ...codeList(
        "Type:",
        FRACTION_CODES.map(([c, l]) => [c, ctx.t(l)])
      )
    ), category === "special" && parts.push(
      ...codeList(
        "Type:",
        SPECIAL_CODES.map(([c, l]) => [c, ctx.t(l)])
      )
    ), category === "custom") {
      let input = textInput(ctx, options.code);
      input.addEventListener("input", () => {
        options.code = input.value, changed();
      });
      let known = [
        .../* @__PURE__ */ new Set([
          ...ctx.workbook().styles.map((s) => s.numFmt),
          ...Object.values(BUILTIN_NUMBER_FORMATS)
        ])
      ].filter(Boolean), list = listBox(ctx, "Type:", (v) => {
        input.value = v, options.code = v, changed();
      });
      list.setItems(known.map((c) => [c, c])), parts.push(field(ctx, "Type:", input), list.element);
    }
    note.textContent = NOTES[category] ? ctx.t(NOTES[category]) : "", area.replaceChildren(...parts), renderNegatives();
  }, categories = listBox(ctx, "Category:", (value) => {
    if (!ready) return;
    let previous = code();
    category = value, options.code = category === "custom" ? previous : LISTS[category]?.[0] ?? options.code, dirty = true, renderOptions(), update2();
  });
  categories.setItems(CATEGORIES.map(([id, label]) => [id, ctx.t(label)])), categories.select(category), renderOptions(), update2(), ready = true;
  let sampleBox = el(ctx, "div");
  sampleBox.append(text(ctx, "Sample", "xve-field-label"), sample);
  let right = el(ctx, "div", "xve-col");
  right.append(sampleBox, area);
  let left = el(ctx, "div");
  left.append(text(ctx, "Category:", "xve-field-label"), categories.element);
  let panel3 = el(ctx, "div");
  return panel3.append(row(ctx, left, right), note), {
    id: "number",
    label: "Number",
    panel: panel3,
    dirty: () => dirty,
    patch: () => ({ numFmt: code() }),
    toDxf: (dxf) => {
      dxf.numFmt = code();
    },
    focus: () => categories.element.focus()
  };
}

// src/xlsx/dialogs/format-cells/protection-tab.ts
function protectionTab(init) {
  let { ctx } = init, p = init.style.protection ?? {}, locked2 = checkbox(ctx, "Locked", p.locked !== false), hidden = checkbox(ctx, "Hidden", !!p.hidden), changed = /* @__PURE__ */ new Set();
  locked2.input.addEventListener("change", () => changed.add("locked")), hidden.input.addEventListener("change", () => changed.add("hidden"));
  let panel3 = el(ctx, "div");
  return panel3.append(
    locked2.wrapper,
    hidden.wrapper,
    text(
      ctx,
      "Locking cells or hiding formulas has no effect until you protect the worksheet (Review tab, Protect Sheet)."
    )
  ), {
    id: "protection",
    label: "Protection",
    panel: panel3,
    dirty: () => changed.size > 0,
    patch: () => {
      let protection = {};
      return changed.has("locked") && (protection.locked = locked2.input.checked), changed.has("hidden") && (protection.hidden = hidden.input.checked), changed.size ? { protection } : {};
    },
    focus: () => locked2.input.focus()
  };
}

// src/xlsx/dialogs/format-cells/tab-color.ts
function openTabColorDialog(ctx) {
  let session = ctx.session(), index = ctx.activeSheet(), sheet = session?.workbook.sheets[index];
  if (!session || !sheet) return Promise.resolve(void 0);
  let grid = swatchGrid(ctx, "Tab Color", "No Color", sheet.tabColor);
  return showDialog(ctx, {
    name: "tab-color",
    heading: "Tab Color",
    body: grid.element,
    opened: () => grid.focus(),
    submit: () => {
      let color = grid.value();
      return session.setTabColor(index, color), { color };
    }
  });
}

// src/xlsx/dialogs/format-cells/index.ts
var dxfAsStyle = (dxf) => ({
  font: dxf.font ?? {},
  fill: dxf.fill ?? { type: "pattern", pattern: "none" },
  border: dxf.border ?? {},
  numFmt: dxf.numFmt ?? "General"
});
function openFormatCells(ctx, props2 = {}) {
  let dxf = props2.dxf, t = target(ctx), style2 = dxf ? dxfAsStyle(dxf) : activeStyle(ctx);
  if (!style2 || !dxf && !t) return Promise.resolve(void 0);
  let init = {
    ctx,
    style: style2,
    dxf: !!dxf,
    value: t ? getCell(t.ws, t.active.row, t.active.col)?.value ?? null : null,
    date1904: ctx.workbook()?.date1904 ?? false,
    props: props2,
    ...t && !dxf ? { target: t } : {}
  }, pages = dxf ? props2.numberOnly ? [numberTab(init)] : [numberTab(init), fontTab(init), borderTab(init), fillTab(init)] : [
    numberTab(init),
    alignmentTab(init),
    fontTab(init),
    borderTab(init),
    fillTab(init),
    protectionTab(init)
  ], initial = pages.some((p) => p.id === props2.tab) ? props2.tab : "number", view = tabs(
    ctx,
    pages.map((p) => ({ id: p.id, label: p.label, panel: p.panel })),
    initial
  );
  return showDialog(ctx, {
    name: "format-cells",
    heading: "Format Cells",
    wide: true,
    body: view.element,
    opened: () => pages.find((p) => p.id === view.current())?.focus?.(),
    submit: () => {
      if (dxf) {
        let next = structuredClone(dxf);
        for (let page of pages) page.dirty() && page.toDxf?.(next);
        return next;
      }
      let changed = pages.filter((p) => p.dirty());
      if (!t || !changed.length) return true;
      let patch = Object.assign({}, ...changed.map((p) => p.patch?.() ?? {}));
      return t.session.batch("Format Cells", () => {
        Object.keys(patch).length && t.session.applyStyle(t.sheet, t.ranges, patch);
        for (let page of changed) page.apply?.(t);
      }), true;
    }
  });
}
function registerFormatCellsDialogs(ctx) {
  ctx.dialogs.register(
    "format-cells",
    (c, props2) => openFormatCells(c, props2 ?? {})
  ), ctx.dialogs.register("tab-color", (c) => openTabColorDialog(c));
}
function selectOn(ctx, sheet, range2) {
  sheet !== ctx.activeSheet() && ctx.setActiveSheet(sheet), ctx.selection.set({ sheet, ranges: [range2], anchor: range2.start, active: range2.start }), ctx.grid()?.scrollTo(range2.start);
}
function resolveReference(ctx, input, depth = 0, r1c1Base2, sheet = ctx.activeSheet()) {
  let workbook = ctx.workbook();
  if (!workbook || depth > 4) return;
  let ref = input.trim().replace(/^=/, "");
  if (!ref) return;
  let target52 = parseSheetReference(workbook, sheet, ref, r1c1Base2);
  if (target52) return target52;
  let bang = ref.lastIndexOf("!");
  if (bang >= 0) {
    let prefix = ref.slice(0, bang), owner = sheetByName(
      workbook,
      prefix.startsWith("'") && prefix.endsWith("'") ? prefix.slice(1, -1).replace(/''/g, "'") : prefix
    );
    if (!owner) return;
    sheet = workbook.sheets.indexOf(owner);
  }
  let named = findDefinedName(workbook, sheet, ref.slice(bang + 1));
  if (!(!named || bang >= 0 && named.localSheet !== sheet))
    return resolveReference(ctx, named.formula, depth + 1, void 0, named.localSheet ?? sheet);
}
function openGoTo(ctx) {
  let workbook = ctx.workbook(), reference = textInput(ctx), confirm, choices = /* @__PURE__ */ new Map();
  for (let named of workbook?.definedNames ?? []) {
    if (named.hidden || named.name.startsWith("_xlnm.")) continue;
    let owner = named.localSheet === void 0 ? void 0 : workbook?.sheets[named.localSheet];
    named.localSheet !== void 0 && !owner || choices.set(owner ? `${quoteSheetName(owner.name)}!${named.name}` : named.name, named);
  }
  let picked2;
  reference.addEventListener("input", () => {
    picked2 = void 0;
  });
  let list = listBox(
    ctx,
    "Go to:",
    (name) => {
      reference.value = name, picked2 = choices.get(name);
    },
    () => confirm?.()
  );
  list.setItems([...choices.keys()].map((name) => [name, name]));
  let special = button(ctx, "Special...");
  return showDialog(
    ctx,
    {
      name: "go-to",
      heading: "Go To",
      body: [
        text(ctx, "Go to:", "xve-field-label"),
        list.element,
        field(ctx, "Reference:", reference)
      ],
      buttons: [special],
      opened: () => reference.focus(),
      submit: () => {
        let base = workbook?.refMode === "R1C1" ? ctx.selection.get().active : void 0;
        if (picked2 && workbook && findDefinedName(workbook, picked2.localSheet ?? -1, picked2.name) !== picked2)
          return invalid(ctx, reference, "Reference is not valid.");
        let target52 = picked2 ? resolveReference(
          ctx,
          picked2.formula,
          1,
          void 0,
          picked2.localSheet ?? ctx.activeSheet()
        ) : resolveReference(ctx, reference.value, 0, base);
        return target52 ? (selectOn(ctx, target52.sheet, target52.range), reference.value.trim()) : invalid(ctx, reference, "Reference is not valid.");
      }
    },
    (open) => {
      confirm = () => open.element.querySelector(".xve-btn-primary")?.click(), special.addEventListener("click", () => {
        open.close(), ctx.dialogs.open("go-to-special");
      });
    }
  );
}
var SPECIAL = [
  ["comments", "Notes"],
  ["constants", "Constants"],
  ["formulas", "Formulas"],
  ["blanks", "Blanks"],
  ["currentRegion", "Current region"],
  ["lastCell", "Last cell"],
  ["conditional", "Conditional formats"],
  ["validation", "Data validation"]
], TYPES = [
  ["numbers", "Numbers"],
  ["text", "Text"],
  ["logicals", "Logicals"],
  ["errors", "Errors"]
];
function openGoToSpecial(ctx) {
  let choice = radios(ctx, "Select", SPECIAL, "comments"), types = TYPES.map(([value, label]) => ({ value, ...checkbox(ctx, label, true) })), typeBox = ctx.host.ownerDocument.createElement("div");
  typeBox.className = "xve-row", typeBox.append(...types.map((t) => t.wrapper));
  let sync = () => {
    let kind = choice.get();
    for (let t of types) t.input.disabled = kind !== "formulas" && kind !== "constants";
  };
  for (let input of choice.inputs) input.addEventListener("change", sync);
  return sync(), showDialog(ctx, {
    name: "go-to-special",
    heading: "Go To Special",
    body: [choice.element, typeBox],
    opened: () => choice.inputs[0]?.focus(),
    submit: () => {
      let kind = choice.get(), chosen = types.filter((t) => t.input.checked).map((t) => t.value);
      if (!selectSpecial(ctx, kind === "formulas" || kind === "constants" ? { kind, types: chosen } : { kind })) {
        ctx.toast(ctx.t("No cells were found."), "info");
        return;
      }
      return kind;
    }
  });
}

// src/xlsx/dialogs/audit-dialogs.ts
var evalBox = (ctx) => {
  let box = el(ctx, "div", "xve-eval-box");
  return box.style.cssText = "font-family:Consolas,monospace;border:1px solid var(--xve-input,var(--office-control-border,#8a8886));padding:6px 8px;min-height:3em;white-space:pre-wrap;word-break:break-all", box;
};
function openEvaluateFormula(ctx, at) {
  let session = ctx.session(), active2 = ctx.selection.get().active, start = at ?? { sheet: ctx.activeSheet(), row: active2.row, col: active2.col };
  if (!session || !FormulaStepper.canEvaluate(session.workbook, start))
    return ctx.toast(ctx.t("Evaluate Formula needs a cell that contains a formula."), "warning"), Promise.resolve(void 0);
  let stepper = new FormulaStepper(session.workbook, session.calc, start), reference = evalBox(ctx), evaluation = evalBox(ctx), stepIn = button(ctx, "Step In"), stepOut = button(ctx, "Step Out"), evaluate = button(ctx, "Evaluate", true), finished = false, paint = () => {
    let view = stepper.view();
    finished = view.finished, reference.textContent = view.reference, evaluation.replaceChildren();
    let { underline } = view, doc = ctx.host.ownerDocument;
    if (underline) {
      let u = doc.createElement("u");
      u.textContent = view.text.slice(underline.start, underline.end), evaluation.append(
        doc.createTextNode(view.text.slice(0, underline.start)),
        u,
        doc.createTextNode(view.text.slice(underline.end))
      );
    } else evaluation.textContent = view.text;
    stepIn.disabled = !view.canStepIn, stepOut.disabled = !view.canStepOut, evaluate.textContent = ctx.t(finished ? "Restart" : "Evaluate");
  };
  stepIn.addEventListener("click", () => (stepper.stepIn(), paint())), stepOut.addEventListener("click", () => (stepper.stepOut(), paint())), evaluate.addEventListener("click", () => {
    finished ? stepper.restart() : stepper.evaluate(), paint();
  }), paint();
  let labelled2 = (key, box) => {
    let wrap = el(ctx, "div");
    return wrap.append(text(ctx, key, "xve-field-label"), box), wrap;
  };
  return showDialog(ctx, {
    name: "evaluate-formula",
    heading: "Evaluate Formula",
    okLabel: null,
    buttons: [stepIn, stepOut, evaluate],
    body: [labelled2("Reference:", reference), labelled2("Evaluation:", evaluation)],
    opened: () => evaluate.focus()
  });
}
var RULE_TEXT = {
  "error-value": ["Error in cell {cell}", "The formula in this cell results in the error {code}."],
  "two-digit-text-year": [
    "Text date with 2-digit year",
    "The date in this cell is stored as text with a two-digit year."
  ],
  "number-as-text": [
    "Number stored as text",
    "The number in this cell is formatted as text or preceded by an apostrophe."
  ],
  "inconsistent-formula": [
    "Inconsistent formula",
    "The formula in this cell differs from the formulas in this area of the spreadsheet."
  ],
  "omits-adjacent-cells": [
    "Formula omits adjacent cells",
    "The formula in this cell refers to a range that has additional numbers adjacent to it."
  ],
  "empty-cell-reference": [
    "Formula refers to empty cells",
    "The formula in this cell refers to cells that are empty."
  ],
  "calculated-column": [
    "Inconsistent calculated column formula",
    "The formula in this cell differs from the formula of the rest of its table column."
  ],
  "list-data-validation": [
    "Invalid list data validation",
    "The value in this cell is not in the allowed list for its data validation rule."
  ],
  "unlocked-formula": [
    "Unlocked cell containing formula",
    "This cell contains a formula and is not locked, so it can still be changed when the sheet is protected."
  ]
};
function openErrorChecking(ctx) {
  let session = ctx.session();
  if (!session) return Promise.resolve(void 0);
  let workbook = session.workbook, sheet = ctx.activeSheet(), active2 = ctx.selection.get().active, issues = findErrors(workbook, sheet, auditState(ctx).rules), current = adjacentIssue(issues, { sheet, row: active2.row, col: active2.col }, 1, true), complete = () => ctx.toast(ctx.t("The error check is complete for the entire sheet."), "info");
  if (!current)
    return complete(), Promise.resolve(void 0);
  let title = el(ctx, "strong"), body = el(ctx, "p", "xve-note"), ignore = button(ctx, "Ignore Error"), edit = button(ctx, "Edit in Formula Bar"), steps = button(ctx, "Show Calculation Steps..."), convert = button(ctx, "Convert to Number"), prev = button(ctx, "Previous"), next = button(ctx, "Next"), close = () => {
  }, show = (issue) => {
    current = issue, selectOn(ctx, issue.sheet, { start: issue, end: issue });
    let [head, detail] = RULE_TEXT[issue.rule], vars = {
      cell: formatAddress({ row: issue.row, col: issue.col }),
      code: issue.code ?? ""
    };
    title.textContent = ctx.t(head, vars), body.textContent = ctx.t(detail, vars), steps.hidden = issue.rule !== "error-value", convert.hidden = issue.rule !== "number-as-text", convert.disabled = ctx.readOnly(), prev.disabled = next.disabled = issues.length < 2;
  }, go = (direction) => {
    if (current) {
      let target52 = adjacentIssue(issues, current, direction);
      target52 && show(target52);
    }
  };
  return prev.addEventListener("click", () => go(-1)), next.addEventListener("click", () => go(1)), ignore.addEventListener("click", () => {
    if (!current) return;
    let done = current;
    session.setIgnoredErrors(done.sheet, withIgnoredError(workbook, done)), issues = findErrors(workbook, sheet, auditState(ctx).rules);
    let target52 = adjacentIssue(issues, done, 1);
    target52 ? show(target52) : (close(), complete());
  }), edit.addEventListener("click", () => {
    close(), ctx.grid()?.beginEdit();
  }), steps.addEventListener("click", () => {
    if (!current) return;
    let at = { sheet: current.sheet, row: current.row, col: current.col };
    close(), openEvaluateFormula(ctx, at);
  }), convert.addEventListener("click", () => {
    if (!current) return;
    let cell = workbook.sheets[current.sheet]?.rows.get(current.row)?.get(current.col), value = typeof cell?.value == "string" ? parseNumberText(cell.value) : void 0;
    if (value === void 0) return;
    session.setCellInput(current.sheet, current.row, current.col, String(value)), issues = findErrors(workbook, sheet, auditState(ctx).rules);
    let target52 = adjacentIssue(issues, current, 1);
    target52 ? show(target52) : (close(), complete());
  }), showDialog(
    ctx,
    {
      name: "error-checking",
      heading: "Error Checking",
      okLabel: null,
      buttons: [prev, next, ignore, edit, steps, convert],
      body: [title, body],
      opened: () => show(current)
    },
    (open) => close = () => open.close()
  );
}
function sanitizeName(label) {
  let name = label.trim().replace(/\s+/g, "_").replace(/[^A-Za-z0-9_.\\?]/g, "");
  if (name)
    return /^[A-Za-z_\\]/.test(name) || (name = `_${name}`), validateDefinedName(name) && (name = `_${name}`), validateDefinedName(name) ? void 0 : name;
}
var abs = (row2, col) => formatAddress({ row: row2, col }).replace(/^([A-Z]+)(\d+)$/, "$$$1$$$2");
function namesFromSelection(ctx, edges) {
  let t = target(ctx);
  if (!t) return [];
  let r = t.range, sheet = quoteSheetName(t.ws.name), label = (row2, col) => {
    let value = getCell(t.ws, row2, col)?.value;
    return value == null || typeof value == "object" ? "" : String(value);
  }, ref = (range2) => {
    let a = abs(range2.start.row, range2.start.col), b = abs(range2.end.row, range2.end.col);
    return `${sheet}!${a === b ? a : `${a}:${b}`}`;
  }, top = edges.includes("top") ? 1 : 0, bottom = edges.includes("bottom") ? 1 : 0, left = edges.includes("left") ? 1 : 0, right = edges.includes("right") ? 1 : 0, out = [], add = (text3, range2) => {
    let name = sanitizeName(text3);
    !name || range2.start.row > range2.end.row || range2.start.col > range2.end.col || out.some((n) => n.name.toLowerCase() === name.toLowerCase()) || out.push({ name, formula: ref(range2) });
  }, rows = { start: r.start.row + top, end: r.end.row - bottom }, cols = { start: r.start.col + left, end: r.end.col - right };
  for (let col = cols.start; col <= cols.end; col++) {
    let range2 = { start: { row: rows.start, col }, end: { row: rows.end, col } };
    top && add(label(r.start.row, col), range2), bottom && add(label(r.end.row, col), range2);
  }
  for (let row2 = rows.start; row2 <= rows.end; row2++) {
    let range2 = { start: { row: row2, col: cols.start }, end: { row: row2, col: cols.end } };
    left && add(label(row2, r.start.col), range2), right && add(label(row2, r.end.col), range2);
  }
  return out;
}
function openCreateNames(ctx) {
  let t = target(ctx);
  if (!t) return Promise.resolve(void 0);
  let header = guessHeader(t.ws, t.range), boxes = [
    ["top", "Top row", header],
    ["left", "Left column", !header],
    ["bottom", "Bottom row", false],
    ["right", "Right column", false]
  ].map(([edge2, label, on]) => ({ edge: edge2, ...checkbox(ctx, label, on) }));
  return showDialog(ctx, {
    name: "create-names",
    heading: "Create Names from Selection",
    body: fieldset(ctx, "Create names from values in the:", ...boxes.map((b) => b.wrapper)),
    opened: () => boxes[0]?.input.focus(),
    submit: () => {
      let chosen = boxes.filter((b) => b.input.checked).map((b) => b.edge), names = namesFromSelection(ctx, chosen);
      if (!names.length) {
        ctx.toast(ctx.t("No names could be created from the selection."), "warning");
        return;
      }
      return t.session.batch("Create names", () => {
        for (let name of names) t.session.setDefinedName(name);
      }), names.length;
    }
  });
}
var absolute = (row2, col) => formatAddress({ row: row2, col }).replace(/^([A-Z]+)(\d+)$/, "$$$1$$$2");
function selectionReference(ctx) {
  let ws = ctx.workbook()?.sheets[ctx.activeSheet()], r = ctx.selection.get().ranges[0];
  if (!ws || !r) return "";
  let a = absolute(r.start.row, r.start.col), b = absolute(r.end.row, r.end.col);
  return `=${quoteSheetName(ws.name)}!${a === b ? a : `${a}:${b}`}`;
}
function openDefineName(ctx, props2 = {}) {
  let session = ctx.session();
  if (!session) return Promise.resolve(void 0);
  let workbook = session.workbook, existing = props2.name ? workbook.definedNames.find((n) => n.name === props2.name && n.localSheet === props2.localSheet) : void 0, name = textInput(ctx, existing?.name ?? ""), scope = select(
    ctx,
    [
      ["workbook", ctx.t("Workbook")],
      ...workbook.sheets.map((s, i) => [String(i), s.name])
    ],
    existing?.localSheet === void 0 ? "workbook" : String(existing.localSheet),
    true
  );
  existing && (scope.disabled = true);
  let comment = textArea(ctx, existing?.comment ?? "", 3), base = ctx.selection.get().active, initial = existing ? existing.formula : selectionReference(ctx).replace(/^=/, ""), refersTo = textInput(ctx, initial ? formulaShown(ctx, initial, base) : "");
  return showDialog(ctx, {
    name: "define-name",
    heading: existing ? "Edit Name" : "New Name",
    body: [
      field(ctx, "Name:", name),
      field(ctx, "Scope:", scope),
      field(ctx, "Comment:", comment),
      field(ctx, "Refers to:", refersTo)
    ],
    opened: () => name.focus(),
    submit: () => {
      let value = name.value.trim(), problem = validateDefinedName(value);
      if (problem) return invalid(ctx, name, problem);
      let localSheet = scope.value === "workbook" ? void 0 : Number(scope.value);
      if (workbook.definedNames.some(
        (n) => n !== existing && n.name.toLowerCase() === value.toLowerCase() && n.localSheet === localSheet
      ))
        return invalid(ctx, name, "The name that you entered already exists. Enter a unique name.");
      let formula = formulaTyped(ctx, refersTo.value, base);
      if (!formula) return invalid(ctx, refersTo, "Enter a reference or a formula.");
      let next = { name: value, formula };
      return localSheet !== void 0 && (next.localSheet = localSheet), comment.value.trim() && (next.comment = comment.value.trim()), session.batch(existing ? "Edit name" : "Define name", () => {
        existing && existing.name.toLowerCase() !== value.toLowerCase() && session.deleteDefinedName(existing.name, existing.localSheet), session.setDefinedName(next);
      }), next;
    }
  });
}
function openFindReplace(ctx, props2 = {}) {
  let doc = ctx.host.ownerDocument, what = textInput(ctx), withText = textInput(ctx), within = select(
    ctx,
    [
      ["sheet", "Sheet"],
      ["workbook", "Workbook"]
    ],
    "sheet"
  ), order = select(
    ctx,
    [
      ["rows", "By Rows"],
      ["columns", "By Columns"]
    ],
    "rows"
  ), lookIn = select(
    ctx,
    [
      ["formulas", "Formulas"],
      ["values", "Values"],
      ["comments", "Notes"]
    ],
    "formulas"
  ), matchCase = checkbox(ctx, "Match case"), whole = checkbox(ctx, "Match entire cell contents"), options = el(ctx, "div", "xve-find-options");
  options.hidden = true, options.append(
    row(
      ctx,
      field(ctx, "Within:", within),
      field(ctx, "Search:", order),
      field(ctx, "Look in:", lookIn)
    ),
    row(ctx, matchCase.wrapper, whole.wrapper)
  );
  let toggle2 = button(ctx, "Options >>");
  toggle2.setAttribute("aria-expanded", "false"), toggle2.addEventListener("click", () => {
    options.hidden = !options.hidden, toggle2.setAttribute("aria-expanded", String(!options.hidden)), toggle2.textContent = ctx.t(options.hidden ? "Options >>" : "Options <<");
  });
  let replaceRow = field(ctx, "Replace with:", withText), findPanel = el(ctx, "div"), replacePanel = el(ctx, "div"), view = tabs(
    ctx,
    [
      { id: "find", label: "Find", panel: findPanel },
      { id: "replace", label: "Replace", panel: replacePanel }
    ],
    props2.tab === "replace" && !ctx.readOnly() ? "replace" : "find"
  ), shared = el(ctx, "div", "xve-tabpanel");
  shared.append(field(ctx, "Find what:", what), replaceRow, row(ctx, toggle2), options);
  let results = el(ctx, "div", "xve-results");
  results.hidden = true;
  let summary = el(ctx, "p", "xve-note");
  summary.hidden = true;
  let findAll = button(ctx, "Find All"), findNext = button(ctx, "Find Next"), replaceOne = button(ctx, "Replace"), replaceAll = button(ctx, "Replace All"), sync = () => {
    let replacing = view.current() === "replace";
    replaceRow.hidden = !replacing, replaceOne.hidden = !replacing, replaceAll.hidden = !replacing;
    let comments = lookIn.querySelector('option[value="comments"]'), values = lookIn.querySelector('option[value="values"]');
    comments && (comments.disabled = replacing), values && (values.disabled = replacing), replacing && (lookIn.value = "formulas");
  }, replaceTab = view.element.querySelector('[data-tab="replace"]');
  replaceTab && ctx.readOnly() && (replaceTab.disabled = true);
  for (let b of view.element.querySelectorAll('[role="tab"]')) b.addEventListener("click", sync);
  view.element.append(shared), sync();
  let query = () => {
    if (!ctx.session() || !what.value) return;
    let q = {
      text: what.value,
      matchCase: matchCase.input.checked,
      wholeCell: whole.input.checked,
      lookIn: lookIn.value,
      order: order.value,
      wildcards: true
    };
    return within.value === "sheet" && (q.sheet = ctx.activeSheet()), q;
  }, current, show = (m) => {
    current = m;
    let at = { row: m.row, col: m.col };
    selectOn(ctx, m.sheet, { start: at, end: at });
  }, notFound = () => ctx.toast(ctx.t("We couldn't find what you were looking for."), "info"), reportRefused = (refused) => {
    refused.length && ctx.toast(
      ctx.t(
        "{count} cell(s) were not replaced because the new value does not match their data validation.",
        { count: refused.length }
      ),
      "warning"
    );
  }, renderResults = (matches) => {
    let session = ctx.session();
    if (!session) return;
    let table = doc.createElement("table"), head = table.createTHead().insertRow();
    for (let label of ["Sheet", "Cell", "Value"]) {
      let th = doc.createElement("th");
      th.scope = "col", th.textContent = ctx.t(label), head.append(th);
    }
    let body = table.createTBody(), address = usesR1C1(ctx) ? formatR1C1Address : formatAddress;
    for (let m of matches) {
      let tr = body.insertRow();
      tr.tabIndex = 0;
      let ws = session.workbook.sheets[m.sheet], cell = ws ? getCell(ws, m.row, m.col) : void 0, at = { row: m.row, col: m.col };
      for (let value of [
        ws?.name ?? "",
        address(at),
        cell?.formula !== void 0 ? formulaShown(ctx, cell.formula, at) : m.text
      ])
        tr.insertCell().textContent = value;
      let pick = () => {
        for (let other of body.rows) other.removeAttribute("aria-selected");
        tr.setAttribute("aria-selected", "true"), show(m);
      };
      tr.addEventListener("click", pick), tr.addEventListener("keydown", (event) => {
        event.key === "Enter" && (event.preventDefault(), event.stopPropagation(), pick());
      });
    }
    summary.textContent = ctx.t("{count} cell(s) found", { count: matches.length }), summary.hidden = false, results.replaceChildren(table), results.hidden = false;
  }, next = (refreshResults = false) => {
    let q = query(), session = ctx.session();
    if (!q || !session) return false;
    let active2 = ctx.selection.get().active, matches = session.findAll(q);
    refreshResults && !results.hidden && renderResults(matches);
    let m = orderFrom(
      matches,
      ctx.activeSheet(),
      active2.row,
      active2.col,
      q.order === "columns"
    )[0];
    return m ? (show(m), true) : (notFound(), false);
  };
  findNext.addEventListener("click", () => {
    next();
  }), findAll.addEventListener("click", () => {
    let q = query(), session = ctx.session();
    if (!q || !session) return;
    let matches = session.findAll(q);
    renderResults(matches), matches.length || notFound();
  }), replaceOne.addEventListener("click", () => {
    let q = query(), session = ctx.session();
    !q || !session || ctx.readOnly() || (current && (ctx.validateReplace?.() ? reportRefused(replaceOneValidated(session, q, withText.value, current).refused) : session.replaceOne(q, withText.value, current)), current = void 0, next(true));
  });
  let replaced;
  return replaceAll.addEventListener("click", () => {
    let q = query(), session = ctx.session();
    if (!q || !session || ctx.readOnly()) return;
    let count;
    if (ctx.validateReplace?.()) {
      let result = replaceAllValidated(session, q, withText.value);
      count = result.replaced, reportRefused(result.refused);
    } else count = session.replaceAll(q, withText.value);
    replaced = (replaced ?? 0) + count, count ? (results.hidden || renderResults(session.findAll(q)), ctx.toast(ctx.t("All done. We made {count} replacements.", { count }), "info")) : notFound();
  }), showDialog(
    ctx,
    {
      name: "find-replace",
      heading: "Find and Replace",
      body: [view.element, summary, results],
      okLabel: null,
      buttons: [replaceAll, replaceOne, findAll, findNext],
      wide: true,
      opened: () => what.focus()
    },
    () => {
      what.addEventListener("keydown", (event) => {
        event.key === "Enter" && (event.preventDefault(), next());
      });
    }
  ).then((result) => result ?? replaced);
}

// src/xlsx/ribbon/caption.ts
function balancedCaption(label) {
  let text3 = label.trim().replace(/\s+/g, " "), best = -1, widest = text3.length;
  for (let i = text3.indexOf(" "); i >= 0; i = text3.indexOf(" ", i + 1)) {
    let longer = Math.max(i, text3.length - i - 1);
    longer < widest && (widest = longer, best = i);
  }
  return best < 0 ? text3 : `${text3.slice(0, best)}
${text3.slice(best + 1)}`;
}
function setLargeCaption(caption, label) {
  caption.textContent = balancedCaption(label), caption.classList.add("ribbon-caption");
}
function disabledReason(ctx, command) {
  return unavailableReason(ctx, command);
}
function describeDisabled(button5, title, reason2) {
  button5.title = reason2 ? `${title}: ${reason2}` : title, reason2 ? button5.setAttribute("aria-description", reason2) : button5.removeAttribute("aria-description");
}
function updateMenuAvailability(button5, title, entries) {
  let items2 = entries.flatMap((entry) => "separator" in entry ? [] : [entry]);
  button5.disabled = items2.every(({ disabled }) => disabled);
  let reason2 = items2[0]?.reason;
  describeDisabled(
    button5,
    title,
    button5.disabled && items2.every((item) => item.reason === reason2) ? reason2 : void 0
  );
}

// src/xlsx/ribbon/shared-gallery.ts
function gallerySections(sections) {
  return sections.map((section) => ({
    columns: section.columns,
    tileWidth: section.tileWidth,
    tileHeight: section.tileHeight,
    ...section.title !== void 0 ? { title: section.title } : {},
    items: section.items.map((item) => ({
      id: item.id,
      label: item.label,
      ...item.preview !== void 0 ? { preview: item.preview } : {},
      ...item.applied !== void 0 ? { applied: item.applied } : {}
    }))
  }));
}
function renderSharedGallery(scope, control, command) {
  let { ctx, doc } = scope;
  defineGallery(doc.defaultView?.customElements);
  let gallery = doc.createElement("office-ui-gallery");
  gallery.classList.add("xve-ribbon-gallery"), command.icon && gallery.setAttribute("icon", command.icon), tagCommand(gallery, command), gallery.addEventListener("office-gallery-pick", (event) => {
    let pick = event;
    ctx.commands.run(command.id, pick.detail.action ?? pick.detail.itemId);
  });
  let update2 = () => {
    gallery.state = {
      id: command.id,
      label: ctx.t(command.label),
      disabled: !ctx.commands.isEnabled(command.id),
      sections: control.sections?.(ctx) ?? []
    }, tagCommand(gallery, command);
    let trigger = gallery.querySelector(".trigger");
    trigger && (tagCommand(trigger, command), describeDisabled(
      trigger,
      ctx.t(command.label),
      trigger.disabled ? disabledReason(ctx, command) : void 0
    ));
  };
  scope.updates.push(update2);
  let { loadSections } = control;
  if (loadSections) {
    let load = () => {
      gallery.removeEventListener("pointerenter", load), gallery.removeEventListener("focusin", load), loadSections(ctx).then(
        () => {
          gallery.isConnected && update2();
        },
        () => {
          gallery.addEventListener("pointerenter", load), gallery.addEventListener("focusin", load);
        }
      );
    };
    gallery.addEventListener("pointerenter", load), gallery.addEventListener("focusin", load);
  }
  return gallery;
}
var localeOf = (panel3) => normalizeEditorLocale(panel3.closest("[data-editor-locale]")?.dataset.editorLocale), GROUP_ICONS = {
  Clipboard: "paste",
  "Drawing Tools": "xl-addPen",
  Stencils: "xl-ruler",
  Convert: "xl-inkToShape",
  Replay: "xl-inkReplay",
  Font: "fontColor",
  Alignment: "alignCenter",
  Number: "numberFormat",
  Styles: "cellStyles",
  Cells: "insertCells",
  Editing: "find",
  Tables: "table",
  Illustrations: "picture",
  Charts: "chart",
  Links: "link",
  "Add-ins": "addIns",
  Sparklines: "xl-chartLine",
  Forms: "forms",
  Filters: "filter",
  Comments: "comment",
  Text: "textBox",
  Symbols: "symbol",
  "Page Setup": "margins",
  "Scale to Fit": "zoom",
  "Sheet Options": "gridlines",
  "Function Library": "fx",
  "Defined Names": "nameManager",
  "Formula Auditing": "traceArrow",
  Calculation: "calculate",
  "Sort & Filter": "sortFilter",
  "Data Tools": "dataValidation",
  Proofing: "spelling",
  Protect: "protect",
  "Sheet View": "view",
  "Workbook Views": "normalView",
  Show: "gridlines",
  Zoom: "zoom",
  Window: "freeze",
  Themes: "xl-themes",
  Arrange: "bringToFront",
  "Get & Transform Data": "xl-getData",
  "Queries & Connections": "xl-connections",
  Forecast: "xl-forecast",
  Outline: "group",
  Accessibility: "accessibility",
  Language: "xl-translate",
  Notes: "comment",
  Macros: "xl-macros",
  Help: "help",
  Properties: "xl-tableName",
  Tools: "xl-convertRange",
  "Table Style Options": "xl-formatTable",
  "Table Styles": "formatTable",
  "Chart Styles": "xl-chartStyles",
  "Chart Layouts": "xl-quickLayout",
  Data: "xl-series",
  Type: "xl-chartType",
  "Series Options": "xl-series",
  Delete: "trash",
  "Current Selection": "xl-formatCells",
  "Insert Shapes": "shapes",
  "Shape Styles": "quickStyles",
  "WordArt Styles": "insertWordArt",
  Size: "fullscreen",
  Adjust: "xl-themeEffects",
  "Picture Styles": "quickStyles",
  "Graphics Styles": "quickStyles",
  "Embedded Object": "open",
  "Create Graphic": "xl-smartArtAddShape",
  Layouts: "xl-smartArtLayout",
  "SmartArt Styles": "quickStyles",
  Slicer: "xl-slicer",
  "Slicer Styles": "quickStyles",
  Buttons: "xl-columnWidth",
  Timeline: "xl-dateTime",
  Sparkline: "xl-chartLine",
  Group: "group",
  PivotTable: "xl-table",
  "Active Field": "xl-sortCustom",
  Filter: "filter",
  Actions: "clear",
  Calculations: "xl-function",
  Layout: "xl-quickLayout",
  "PivotTable Style Options": "xl-formatTable",
  "PivotTable Styles": "formatTable"
}, overflow = createRibbonOverflow({
  icon: ribbonIcon,
  moreLabel: (panel3) => translate(localeOf(panel3), "More"),
  groupIcons: GROUP_ICONS,
  fallbackIcon: "select",
  ribbon: ".xve-ribbon",
  command: "button[data-command]",
  setCaption: setLargeCaption,
  reserveCaptions: true,
  // Home folds as Excel's does: Add-ins, Editing and Cells first, then Number before Styles
  // (Excel keeps Conditional Formatting, Format as Table and Cell Styles longer), then the rest
  // from the right.
  groupPriority: (group) => {
    if (group.parentElement?.dataset.ribbonTab !== "home") return 0;
    let label = group.dataset.label ?? "";
    return ["Add-ins", "Editing", "Cells"].includes(label) ? 0 : label === "Number" ? 1 : 2;
  }
}); overflow.fitPanel; var attachRibbonOverflow = overflow.attach, closeRibbonOverflow = overflow.close, refitRibbon = overflow.refit;

// src/xlsx/ribbon/cell-style-gallery.ts
var INLINE_STYLES = ["Normal", "Bad", "Good", "Neutral"];
function previewSvg(doc, label, preview) {
  let style2 = doc.createElement("span").style;
  style2.cssText = preview ?? "";
  let ns = "http://www.w3.org/2000/svg", svg = doc.createElementNS(ns, "svg");
  svg.setAttribute("xmlns", ns), svg.setAttribute("viewBox", "0 0 100 24");
  let fill = doc.createElementNS(ns, "rect");
  fill.setAttribute("width", "100"), fill.setAttribute("height", "24"), fill.setAttribute("fill", style2.backgroundColor || "#ffffff");
  let text3 = doc.createElementNS(ns, "text");
  return text3.setAttribute("x", "5"), text3.setAttribute("y", "17"), text3.setAttribute("font-size", "12"), text3.setAttribute("font-family", "Segoe UI, sans-serif"), text3.setAttribute("font-weight", style2.fontWeight || "400"), text3.setAttribute("font-style", style2.fontStyle || "normal"), text3.setAttribute("fill", style2.color || "#222222"), text3.textContent = label, svg.append(fill, text3), svg.outerHTML;
}
function renderCellStyleGallery(scope, control, command) {
  let gallery = renderSharedGallery(
    scope,
    {
      ...control,
      sections: (ctx) => [
        {
          columns: 4,
          tileWidth: 100,
          tileHeight: 24,
          items: control.items(ctx).map((item) => ({
            ...item,
            preview: previewSvg(scope.doc, ctx.t(item.label), item.preview)
          }))
        }
      ]
    },
    command
  );
  return gallery.classList.add("xve-cell-styles"), scope.updates.push(() => {
    let state = gallery.state;
    if (!state) return;
    let items2 = state.sections.flatMap((section) => section.items);
    gallery.state = {
      ...state,
      moreLabel: scope.ctx.t(command.label),
      inline: INLINE_STYLES.flatMap((id) => items2.filter((item) => item.id === id))
    }, tagCommand(gallery, command);
    let trigger = gallery.querySelector(".trigger");
    trigger && tagCommand(trigger, command);
  }), gallery;
}
function wireCellStyleGalleries(root) {
  let fit = () => {
    let wide = root.getBoundingClientRect().width >= 1550;
    for (let gallery of root.querySelectorAll(".xve-cell-styles"))
      wide ? gallery.setAttribute("mode", "inline") : gallery.removeAttribute("mode");
    refitRibbon(root);
  }, Observer = root.ownerDocument.defaultView?.ResizeObserver;
  if (!Observer) return () => {
  };
  let observer = new Observer(fit);
  return observer.observe(root), () => observer.disconnect();
}

// src/xlsx/ribbon/controls-input.ts
var optionsOf = (ctx, control) => {
  try {
    return typeof control.options == "function" ? control.options(ctx) : control.options;
  } catch {
    return [];
  }
}, valueOf = (ctx, command) => {
  try {
    return command.value?.(ctx) ?? "";
  } catch {
    return "";
  }
}, isFontList = (id) => /font(-name|-family)?$/i.test(id);
function renderSelect(scope, control, command) {
  let input = control.editable ? renderCombo(scope, control, command) : renderNativeSelect(scope, control, command);
  if (!control.showLabel) return input;
  let label = el2(scope.doc, "label", "ribbon-labelled-select");
  return label.append(scope.ctx.t(command.label), input), label;
}
function renderNativeSelect(scope, control, command) {
  let { ctx, doc } = scope, select2 = el2(doc, "select", "ribbon-select");
  tagCommand(select2, command), select2.setAttribute("aria-label", ctx.t(command.label)), select2.title = tooltip(ctx, command), control.width && (select2.style.width = `${control.width}px`);
  let signature = "", fill = () => {
    let options = optionsOf(ctx, control), next = JSON.stringify(options);
    next !== signature && (signature = next, select2.replaceChildren(...options.map(({ value, label }) => new Option(ctx.t(label), value))));
  };
  return select2.addEventListener("change", () => {
    ctx.commands.run(command.id, select2.value);
  }), scope.updates.push(() => {
    fill(), select2.disabled = !ctx.commands.isEnabled(command.id);
    let value = valueOf(ctx, command), custom = select2.querySelector("option[data-custom]");
    ![...select2.options].some(
      (option) => option.value === value && !option.dataset.custom
    ) && value ? (custom ??= select2.appendChild(new Option(value, value)), custom.dataset.custom = "", custom.value = value, custom.textContent = value) : custom?.remove(), select2.value = value, select2.title = select2.selectedOptions[0]?.textContent || tooltip(ctx, command);
  }), select2;
}
function renderCombo(scope, control, command) {
  let { ctx, doc } = scope, wrap = el2(doc, "div", "ribbon-combo");
  control.width && (wrap.style.width = `${control.width}px`);
  let input = el2(doc, "input");
  input.type = "text", tagCommand(input, command), input.setAttribute("role", "combobox"), input.setAttribute("aria-label", ctx.t(command.label)), input.setAttribute("aria-autocomplete", "list"), input.setAttribute("aria-expanded", "false"), input.title = tooltip(ctx, command), input.autocomplete = "off", input.spellcheck = false;
  let committed = "", commit = (text3) => {
    let value = text3.trim();
    if (!value) {
      input.value = committed;
      return;
    }
    committed = value, input.value = value, ctx.commands.run(command.id, value);
  }, caret = el2(doc, "button", "ribbon-caret");
  caret.type = "button", caret.tabIndex = -1, caret.setAttribute("aria-hidden", "true"), caret.append(ribbonIcon(doc, "caret", 12)), caret.addEventListener("mousedown", (event) => event.preventDefault());
  let open = () => openList(
    wrap,
    withCurrent(
      optionsOf(ctx, control).map(({ value, label }) => ({ value, label: ctx.t(label) })),
      input.value.trim()
    ),
    input.value.trim(),
    (value) => {
      commit(value), ctx.grid()?.focus();
    },
    { preview: isFontList(command.id), expanded: input }
  );
  return caret.addEventListener("click", open), input.addEventListener("focus", () => input.select()), input.addEventListener("keydown", (event) => {
    event.key === "Enter" ? (event.preventDefault(), commit(input.value), ctx.grid()?.focus()) : event.key === "Escape" ? (input.value = committed, ctx.grid()?.focus()) : event.key === "ArrowDown" && event.altKey === false && (event.preventDefault(), open());
  }), input.addEventListener("change", () => commit(input.value)), scope.updates.push(() => {
    let enabled = ctx.commands.isEnabled(command.id);
    input.disabled = !enabled, caret.disabled = !enabled, !(doc.activeElement === input || input.matches(":focus")) && (committed = valueOf(ctx, command), input.value = committed);
  }), wrap.append(input, caret), wrap;
}
function withCurrent(items2, current) {
  if (!current || items2.some((item) => item.value === current)) return items2;
  let compare = (a, b) => a.localeCompare(b, void 0, { numeric: true }), at = items2.findIndex((item) => compare(item.value, current) > 0), entry = { value: current, label: current };
  return at < 0 ? [...items2, entry] : [...items2.slice(0, at), entry, ...items2.slice(at)];
}
function safeSvg(doc, markup) {
  if (typeof DOMParser > "u") return null;
  let parsed = new DOMParser().parseFromString(markup, "image/svg+xml"), svg = parsed.documentElement;
  if (svg.nodeName !== "svg" || parsed.getElementsByTagName("parsererror").length) return null;
  for (let node of [svg, ...svg.querySelectorAll("*")]) {
    if (/^(script|foreignObject|iframe|object|embed)$/i.test(node.localName)) {
      node.remove();
      continue;
    }
    for (let attribute of [...node.attributes]) {
      let value = attribute.value.trim().toLowerCase();
      (/^on/i.test(attribute.name) || /^(?:javascript|vbscript|data):/i.test(value.replace(/[\p{Cc}\p{Z}]/gu, "")) || /href$/i.test(attribute.name) && !value.startsWith("#")) && node.removeAttribute(attribute.name);
    }
  }
  return doc.importNode(svg, true);
}
function applyPreview(node, preview, label) {
  let svg = preview?.trimStart().startsWith("<svg") ? safeSvg(node.ownerDocument, preview) : null;
  svg ? node.append(svg) : (preview && !preview.trimStart().startsWith("<") && (node.style.cssText = preview), node.textContent = label);
}
function renderGallery(scope, control, command) {
  if (command.id === "home.cell-styles" && !control.sections)
    return renderCellStyleGallery(scope, control, command);
  if (control.sections) return renderSharedGallery(scope, control, command);
  let { ctx, doc } = scope, label = ctx.t(command.label), button5 = el2(doc, "button", "ribbon-large ribbon-gallery-button");
  button5.type = "button", tagCommand(button5, command), button5.setAttribute("aria-label", label), button5.setAttribute("aria-haspopup", "true"), button5.setAttribute("aria-expanded", "false"), button5.title = tooltip(ctx, command);
  let caption = el2(doc, "span");
  setLargeCaption(caption, label), button5.append(ribbonIcon(doc, command.icon, 28), caption, ribbonIcon(doc, "caret", 12)), button5.addEventListener("mousedown", (event) => event.preventDefault());
  let items2 = () => {
    try {
      return control.items(ctx);
    } catch {
      return [];
    }
  };
  return button5.addEventListener("click", async () => {
    if (button5.getAttribute("aria-busy") === "true") return;
    if (button5.getAttribute("aria-expanded") === "true") {
      closeRibbonPopover();
      return;
    }
    let list;
    if (control.loadItems) {
      button5.setAttribute("aria-busy", "true");
      try {
        list = await control.loadItems(ctx);
      } catch {
        button5.isConnected && ctx.toast(ctx.t("Could not load the gallery."), "error");
        return;
      } finally {
        button5.removeAttribute("aria-busy");
      }
      if (!button5.isConnected || button5.disabled) return;
    } else list = items2();
    closeRibbonPopover();
    let pop = el2(doc, "div", "ribbon-popover ribbon-gallery-menu");
    pop.setAttribute("role", "menu"), pop.setAttribute("aria-label", label), control.columns && (pop.classList.add("ribbon-gallery-compact"), pop.style.setProperty("--gallery-columns", String(control.columns)));
    let group = pop, section;
    for (let item of list) {
      item.section !== section && (section = item.section, group = section ? galleryGroup(doc, pop, ctx.t(section)) : pop);
      let tile2 = el2(doc, "button", "ribbon-gallery-item");
      tile2.type = "button", tile2.setAttribute("role", "menuitem");
      let name = ctx.t(item.label);
      tile2.setAttribute("aria-label", name), tile2.title = name;
      let preview = el2(doc, "span", "ribbon-gallery-preview");
      preview.setAttribute("aria-hidden", "true"), applyPreview(preview, item.preview, name), tile2.append(preview), tile2.addEventListener("mousedown", (event) => event.preventDefault()), tile2.addEventListener("click", () => {
        closeRibbonPopover(), ctx.commands.run(command.id, item.id);
      }), group.append(tile2);
    }
    arrowNavigation(pop, '[role="menuitem"]'), mountPopover(button5, pop) && pop.querySelector('[role="menuitem"]')?.focus();
  }), scope.updates.push(() => {
    button5.disabled = !ctx.commands.isEnabled(command.id), describeDisabled(
      button5,
      tooltip(ctx, command),
      button5.disabled ? disabledReason(ctx, command) : void 0
    );
  }), button5;
}
function galleryGroup(doc, pop, label) {
  let group = el2(doc, "div", "ribbon-gallery-section");
  group.setAttribute("role", "group"), group.setAttribute("aria-label", label);
  let heading2 = el2(doc, "div", "ribbon-gallery-heading");
  return heading2.setAttribute("aria-hidden", "true"), heading2.textContent = label, group.append(heading2), pop.append(group), group;
}
var el2 = (doc, tag, className = "") => {
  let node = doc.createElement(tag);
  return className && (node.className = className), node;
}, tooltip = (ctx, command) => (command.shortcut ? `${ctx.t(command.label)} (${command.shortcut})` : ctx.t(command.label)) + (command.description ? `
${ctx.t(command.description)}` : "");
function tagCommand(node, command) {
  node.dataset.command = command.id, node.dataset.labelKey = command.label;
}
function plainButton(scope, className, opensAddIns = false) {
  let button5 = el2(scope.doc, "button", className);
  return button5.type = "button", opensAddIns || button5.addEventListener("mousedown", (event) => event.preventDefault()), button5;
}
function commandButton(scope, command, options = {}) {
  let { ctx, doc } = scope, large = options.size === "large", opensAddIns = command.icon === "addIns", button5 = plainButton(scope, large ? "ribbon-large" : "ribbon-small", opensAddIns);
  tagCommand(button5, command);
  let label = ctx.t(command.label);
  if (button5.setAttribute("aria-label", label), button5.title = tooltip(ctx, command), button5.append(ribbonIcon(doc, command.icon, large ? 28 : 16)), large && options.caption !== false || options.showLabel || !command.icon) {
    let caption = el2(doc, "span");
    large ? setLargeCaption(caption, label) : caption.textContent = label, button5.append(caption), large || button5.classList.add("ribbon-labelled");
  }
  return button5.addEventListener("click", () => {
    ctx.commands.run(command.id);
  }), scope.updates.push(() => {
    button5.disabled = !ctx.commands.isEnabled(command.id), describeDisabled(
      button5,
      tooltip(ctx, command),
      button5.disabled ? disabledReason(ctx, command) : void 0
    ), options.toggle && button5.setAttribute("aria-pressed", String(safe(() => command.checked?.(ctx)) ?? false));
  }), button5;
}
var safe = (read) => {
  try {
    return read();
  } catch {
    return;
  }
};
function menuEntries2(scope, items2) {
  let { ctx } = scope, entries = [];
  for (let item of items2) {
    if (isMenuSeparator(item)) {
      entries.length && !("separator" in entries[entries.length - 1]) && entries.push(item);
      continue;
    }
    let command = ctx.commands.get(item.command);
    if (!command || scope.isHidden(command.id)) continue;
    let icon16 = item.icon ?? command.icon, checked = item.arg === void 0 ? safe(() => command.checked?.(ctx)) : void 0, disabled = !ctx.commands.isEnabled(command.id), reason2 = disabled ? disabledReason(ctx, command) : void 0;
    entries.push({
      label: ctx.t(item.label ?? command.label),
      ...icon16 ? { icon: icon16 } : {},
      ...command.shortcut ? { shortcut: command.shortcut } : {},
      ...checked === void 0 ? {} : { checked },
      disabled,
      ...reason2 ? { reason: reason2 } : {},
      run: () => {
        let origin = ctx.root.activeElement;
        Promise.resolve(ctx.commands.run(command.id, item.arg)).then(() => {
          let active2 = ctx.root.activeElement;
          (active2 === origin && active2?.closest('[part~="ribbon"]') || !active2 && ctx.host.ownerDocument.activeElement === ctx.host.ownerDocument.body) && ctx.grid()?.focus();
        });
      }
    });
  }
  for (; entries.length && "separator" in entries[entries.length - 1]; ) entries.pop();
  return entries;
}
function caretButton(scope, label) {
  let caret = plainButton(scope, "ribbon-caret");
  return caret.dataset.splitCaret = "", caret.setAttribute("aria-haspopup", "true"), caret.setAttribute("aria-expanded", "false"), caret.setAttribute("aria-label", scope.ctx.t("{label} options", { label })), caret.title = caret.getAttribute("aria-label") ?? "", caret.append(ribbonIcon(scope.doc, "caret", 12)), caret;
}
function renderSplit(scope, control, command) {
  let { ctx, doc } = scope, large = control.size === "large", wrap = el2(doc, "div", large ? "ribbon-split ribbon-split-large" : "ribbon-split"), ribbonCommand = control.label === void 0 ? command : { ...command, label: control.label }, main = commandButton(scope, ribbonCommand, {
    size: control.size ?? "small",
    caption: false,
    ...control.showLabel === void 0 ? {} : { showLabel: control.showLabel }
  }), label = ctx.t(ribbonCommand.label), caret = caretButton(scope, label);
  if (large) {
    let caption = el2(doc, "span");
    setLargeCaption(caption, label), caret.prepend(caption);
  }
  return caret.addEventListener("click", () => openMenu(caret, menuEntries2(scope, control.menu), label)), scope.updates.push(() => {
    let title = caret.getAttribute("aria-label") ?? label;
    main.disabled ? updateMenuAvailability(caret, title, menuEntries2(scope, control.menu)) : (caret.disabled = false, describeDisabled(caret, title));
  }), wrap.append(main, caret), wrap;
}
function renderMenu(scope, control) {
  let { ctx, doc } = scope, large = control.size === "large", label = ctx.t(control.label), button5 = plainButton(
    scope,
    large ? "ribbon-large ribbon-menu-button" : "ribbon-small ribbon-labelled ribbon-menu-button"
  );
  button5.dataset.labelKey = control.label, button5.dataset.menuCommands = control.items.flatMap((item) => isMenuSeparator(item) ? [] : [item.command]).join(" "), button5.setAttribute("aria-label", label), button5.setAttribute("aria-haspopup", "true"), button5.setAttribute("aria-expanded", "false"), button5.title = label, button5.append(ribbonIcon(doc, control.icon, large ? 28 : 16));
  let caption = el2(doc, "span");
  return large ? setLargeCaption(caption, label) : caption.textContent = label, button5.append(caption, ribbonIcon(doc, "caret", 12)), button5.addEventListener(
    "click",
    () => openMenu(button5, menuEntries2(scope, control.items), label)
  ), scope.updates.push(() => {
    updateMenuAvailability(button5, label, menuEntries2(scope, control.items));
  }), button5;
}
var initialColor = (id) => /fill|highlight/i.test(id) ? { rgb: "FFFF00" } : /font/i.test(id) ? { rgb: "FF0000" } : void 0;
function renderColor(scope, control, command) {
  let { ctx, doc } = scope, wrap = el2(doc, "div", "ribbon-split"), label = ctx.t(control.label), main = plainButton(scope, "ribbon-small ribbon-color");
  tagCommand(main, command), main.setAttribute("aria-label", label), main.title = command.shortcut ? `${label} (${command.shortcut})` : label, main.append(ribbonIcon(doc, control.icon, 16));
  let current = initialColor(command.id), paint = () => main.style.setProperty("--bar", cssColor(current, ctx.workbook()?.theme));
  paint(), main.addEventListener("click", () => {
    ctx.commands.run(command.id, current);
  });
  let caret = caretButton(scope, label), fill = /fill|highlight/i.test(command.id);
  return caret.addEventListener(
    "click",
    () => openColorGrid(
      caret,
      (color) => {
        current = color, paint(), ctx.commands.run(command.id, color);
      },
      {
        t: ctx.t,
        automaticLabel: fill ? "No Fill" : "Automatic",
        ...ctx.workbook() ? { theme: ctx.workbook().theme } : {}
      }
    )
  ), scope.updates.push(() => {
    let enabled = ctx.commands.isEnabled(command.id);
    main.disabled = !enabled, caret.disabled = !enabled, paint();
  }), wrap.append(main, caret), wrap;
}
function renderControl(scope, control, inStack = false) {
  let { ctx, doc } = scope;
  switch (control.kind) {
    case "separator":
      return el2(doc, "div", "ribbon-separator");
    case "stack": {
      let stack2 = el2(doc, "div", "ribbon-stack");
      for (let child of control.controls) {
        let node = renderControl(scope, child, true);
        node && stack2.append(node);
      }
      return stack2.childElementCount ? stack2 : null;
    }
    case "menu":
      return renderMenu(scope, control);
  }
  let command = ctx.commands.get(control.command);
  if (!command) return null;
  switch (control.kind) {
    case "element": {
      let node = control.render(ctx, (refresh) => scope.updates.push(refresh));
      return tagCommand(node, command), node;
    }
    case "button":
      return commandButton(scope, command, {
        size: inStack ? "small" : control.size ?? "small",
        ...control.showLabel === void 0 ? {} : { showLabel: control.showLabel }
      });
    case "toggle":
      return commandButton(scope, command, {
        size: inStack ? "small" : control.size ?? "small",
        toggle: true,
        ...control.showLabel === void 0 ? {} : { showLabel: control.showLabel }
      });
    case "split":
      return renderSplit(scope, control, command);
    case "color":
      return renderColor(scope, control, command);
    case "select":
      return renderSelect(scope, control, command);
    case "gallery":
      return renderGallery(scope, control, command);
  }
}

// src/xlsx/shortcut-help.ts
function shortcutRows(ctx, mac = isMacPlatform()) {
  let rows = [], seen = /* @__PURE__ */ new Set();
  for (let shortcut of SHORTCUTS) {
    let command = shortcut.command ? ctx.commands.get(shortcut.command) : void 0;
    if (shortcut.command && !command) continue;
    let keys = displayKeys(shortcut, mac).join(" / ");
    rows.push({ label: ctx.t(command?.label ?? shortcut.label), keys }), shortcut.command && seen.add(shortcut.command);
  }
  for (let command of ctx.commands.list())
    !command.shortcut || seen.has(command.id) || rows.push({ label: ctx.t(command.label), keys: command.shortcut });
  let unique = /* @__PURE__ */ new Set();
  return rows.filter((row2) => {
    let key = `${row2.label}|${row2.keys}`;
    return unique.has(key) ? false : (unique.add(key), true);
  });
}
function createShortcutHelp(ctx, onClose) {
  let doc = ctx.host.ownerDocument, element = el2(doc, "section", "xve-dialog xve-shortcut-help");
  element.setAttribute("role", "dialog"), element.setAttribute("aria-modal", "true"), element.hidden = true;
  let heading2 = el2(doc, "h2");
  heading2.id = "xve-shortcut-help-title", element.setAttribute("aria-labelledby", heading2.id);
  let note = el2(doc, "p"), table = el2(doc, "table"), closeButton = el2(doc, "button", "xve-dialog-primary");
  closeButton.type = "button";
  let actions = el2(doc, "div", "xve-dialog-actions");
  actions.append(closeButton), element.append(heading2, note, table, actions);
  let close = () => {
    element.hidden || (element.hidden = true, onClose());
  };
  return closeButton.addEventListener("click", close), element.addEventListener("keydown", (event) => {
    event.key === "Escape" ? (event.preventDefault(), event.stopPropagation(), close()) : event.key === "Tab" && (event.preventDefault(), closeButton.focus());
  }), {
    element,
    get isOpen() {
      return !element.hidden;
    },
    open() {
      heading2.textContent = ctx.t("Keyboard shortcuts"), note.textContent = ctx.t("Grid keys (arrows, Enter, Tab, F2) work while a cell is selected."), closeButton.textContent = ctx.t("Close"), table.replaceChildren();
      let head = table.createTHead().insertRow();
      for (let text3 of ["Action", "Keys"]) {
        let cell = el2(doc, "th");
        cell.scope = "col", cell.textContent = ctx.t(text3), head.append(cell);
      }
      let body = table.createTBody();
      for (let row2 of shortcutRows(ctx)) {
        let tr = body.insertRow();
        tr.insertCell().textContent = row2.label;
        let kbd = el2(doc, "kbd");
        kbd.textContent = row2.keys, tr.insertCell().append(kbd);
      }
      element.hidden = false, element.scrollTop = 0, closeButton.focus({ preventScroll: true });
    },
    close
  };
}

// src/xlsx/dialogs/help-dialogs.ts
function openShortcutHelp(ctx) {
  let doc = ctx.host.ownerDocument, box = el(ctx, "div", "xve-results"), table = doc.createElement("table"), head = table.createTHead().insertRow();
  for (let label of ["Action", "Keys"]) {
    let th = doc.createElement("th");
    th.scope = "col", th.textContent = ctx.t(label), head.append(th);
  }
  let body = table.createTBody();
  for (let r of shortcutRows(ctx)) {
    let tr = body.insertRow();
    tr.insertCell().textContent = r.label, tr.insertCell().textContent = r.keys;
  }
  return box.append(table), box.style.maxHeight = "360px", showDialog(ctx, {
    name: "shortcut-help",
    heading: "Keyboard Shortcuts",
    okLabel: null,
    body: box,
    wide: true
  });
}
var SUPPORTED_FEATURES = [
  "Cell editing with undo and redo",
  "Formulas calculated by the built-in calculation engine",
  "Number formats",
  "Conditional formatting display",
  "Tables",
  "Charts (display and basic editing)",
  "PivotChart",
  "Recommended PivotTables",
  "PivotTable Analyze and Design for editable worksheet PivotTables",
  "PivotTable label, value and Top 10 filters, calculated fields and shared caches",
  "PivotTable date fields on the rows, columns and values, Date Filters and filters on date group items",
  "WordArt styles and text transforms",
  "Worksheet shapes, text boxes, pictures, charts and groups",
  "Picture and shape formatting, sizing and alternative text",
  "Print scaling, Print Titles, worksheet backgrounds and header and footer editing",
  "Local GLB models and embedded Office files with static previews",
  "Sparklines (create, format and clear)",
  "Worksheet PivotTables with nested rows and columns, up to sixteen values and a report filter",
  "Calculated items, date report filters and timelines connected to several PivotTables",
  "Comments and notes",
  "Notes: edit, delete, show or hide, and convert to comments",
  "Check Accessibility pane with go-to and fixes",
  "Spelling, Thesaurus and Translate through host-supplied providers",
  "In-cell pictures and cached linked data cards",
  "Editing threaded comment replies",
  "Resolving and reopening comments",
  "Hyperlinks",
  "Microsoft Forms response links",
  "Data validation",
  "Sort and filter",
  "AutoFilter drop-down: value checklist with search, Text, Number and Date filters, Top 10, Above and Below Average, colour and custom criteria",
  "AutoFilter on table headers, the date-hierarchy checklist and icon filters from the menu",
  "Flash Fill, Subtotal and Consolidate",
  "Changing the workbook theme",
  "Creating @mentions",
  "Opening and saving OpenDocument spreadsheets (.ods and .fods)",
  "Opening .xls, .xla and .xlsb files and saving binary copies with supported cell value changes",
  "Editing rich text and selected cell formats in an .xlsb copy",
  "Saving supported formulas with cached results in an .xlsb copy",
  "Saving local button assignments and drawing macro links after module renames in an .xlsb copy",
  "Saving row heights, column widths, tab visibility and colors, display and calculation settings in an .xlsb copy",
  "Saving supported changes to existing unsigned VBA projects in .xls, .xla and .xlsb copies",
  "Running local VBA macros from buttons, pictures, shapes and charts after you enable macros",
  "Queries & Connections and Edit Links, refreshed with data the host supplies",
  "Freeze panes",
  "Formula auditing: Trace Precedents and Dependents, Remove Arrows, Evaluate Formula, Error Checking and Watch Window"
], UNSUPPORTED_FEATURES = [
  "Unmodeled PivotTable layouts, grouping, slicers and external data sources (preserved)",
  "Multiple/dynamic report filters and repeated column captions (preserved)",
  "Creating binary workbooks, adding, deleting or moving sheets in binary copies, and editing formulas or formatting in .xls or .xla copies",
  "ActiveX execution and buttons that call macros in other workbooks",
  "Interactive 3D editing and opening OLE objects in place",
  "External formula services: CUBE*, WEBSERVICE, STOCKHISTORY, RTD, IMAGE, COPILOT, TRANSLATE and DETECTLANGUAGE",
  "IMAGE requires a host image fetcher. Linked data refresh is unavailable.",
  "Authoring artistic picture effects and removing picture backgrounds",
  "The View > Window group (New Window, Arrange All, Side by Side): one window per workbook",
  "Microsoft Forms response synchronization and Microsoft Marketplace add-in execution",
  "Running Power Query (M) queries"
];
function bullets(ctx, items2) {
  let list = el(ctx, "ul");
  for (let item of items2) {
    let li = el(ctx, "li");
    li.textContent = ctx.t(item), list.append(li);
  }
  return list;
}
function openFeatureStatus(ctx) {
  return showDialog(ctx, {
    name: "feature-status",
    heading: "About and Feature Status",
    okLabel: null,
    wide: true,
    body: [
      text(
        ctx,
        "This spreadsheet editor opens, edits and saves Excel workbooks in the browser. It is not Microsoft Excel and does not support every Excel feature.",
        "xve-message"
      ),
      fieldset(ctx, "Supported", bullets(ctx, SUPPORTED_FEATURES)),
      fieldset(ctx, "Not supported yet", bullets(ctx, UNSUPPORTED_FEATURES))
    ]
  });
}
var FUNCTION_CATEGORIES = () => [...new Set(FUNCTION_CATALOG.map((f) => f.category))].sort();
function searchFunctions(query) {
  let q = query.trim().toLowerCase();
  if (!q) return [...FUNCTION_CATALOG];
  let words = q.split(/\s+/), byName = FUNCTION_CATALOG.filter((f) => f.name.toLowerCase().includes(q)), byText = FUNCTION_CATALOG.filter(
    (f) => !byName.includes(f) && words.every((w) => f.description.toLowerCase().includes(w))
  );
  return [...byName, ...byText];
}
function openInsertFunction(ctx, props2 = {}) {
  let search = textInput(ctx);
  search.placeholder = ctx.t("Type a brief description of what you want to do and then click Go");
  let go = button(ctx, "Go"), initial = props2.category === "all" ? "all" : props2.category && props2.category !== "recent" ? props2.category : "recent", category = select(
    ctx,
    [
      ["recent", "Most Recently Used"],
      ["all", "All"],
      ...FUNCTION_CATEGORIES().map((c) => [c, c])
    ],
    initial
  ), syntax = el(ctx, "p", "xve-syntax");
  syntax.style.fontWeight = "600";
  let description = el(ctx, "p", "xve-note"), args = textInput(ctx), confirm, describe = (name) => {
    let info = FUNCTION_CATALOG.find((f) => f.name === name);
    syntax.textContent = info?.syntax ?? "", description.textContent = info ? ctx.t(info.description) : "";
  }, list = listBox(ctx, "Select a function:", describe, () => confirm?.()), fill = (items2) => {
    list.setItems(items2.map((f) => [f.name, f.name]));
    let first = items2[0];
    first ? list.select(first.name) : describe("");
  }, byCategory = () => {
    let c = category.value;
    return c === "all" ? [...FUNCTION_CATALOG] : c === "recent" ? recentFunctions().flatMap((name) => FUNCTION_CATALOG.filter((f) => f.name === name)) : FUNCTION_CATALOG.filter((f) => f.category === c);
  };
  category.addEventListener("change", () => fill(byCategory()));
  let runSearch = () => fill(searchFunctions(search.value));
  return go.addEventListener("click", runSearch), search.addEventListener("keydown", (event) => {
    event.key === "Enter" && (event.preventDefault(), event.stopPropagation(), runSearch());
  }), fill(byCategory()), props2.fn && FUNCTION_CATALOG.some((f) => f.name === props2.fn) && (byCategory().some((f) => f.name === props2.fn) || (category.value = "all", fill(byCategory())), list.select(props2.fn)), showDialog(
    ctx,
    {
      name: "insert-function",
      heading: "Insert Function",
      wide: true,
      body: [
        row(ctx, field(ctx, "Search for a function:", search), go),
        field(ctx, "Or select a category:", category),
        text(ctx, "Select a function:", "xve-field-label"),
        list.element,
        syntax,
        description,
        field(ctx, "Arguments (optional):", args)
      ],
      opened: () => search.focus(),
      submit: () => {
        let name = list.value();
        if (!name) return;
        let typed = args.value.trim();
        return insertFunctionCall(ctx, name, typed || void 0), name;
      }
    },
    (open) => {
      confirm = () => open.element.querySelector(".xve-btn-primary")?.click();
    }
  );
}
var FILTERS = [
  ["all", "All"],
  ["worksheet", "Names Scoped to Worksheet"],
  ["workbook", "Names Scoped to Workbook"],
  ["errors", "Names with Errors"],
  ["noErrors", "Names without Errors"]
], valueText = (value) => value == null ? "" : isCellError(value) ? value.error : typeof value == "boolean" ? value ? "TRUE" : "FALSE" : String(value);
function nameValue(ctx, name) {
  let session = ctx.session();
  if (!session) return { text: "", error: false };
  try {
    let value = session.calc.evaluate(name.formula, {
      sheet: name.localSheet ?? ctx.activeSheet(),
      row: 0,
      col: 0
    });
    return { text: valueText(value), error: isCellError(value) };
  } catch {
    return { text: "#NAME?", error: true };
  }
}
var visibleNames = (names) => names.filter((n) => !n.hidden && !n.name.startsWith("_xlnm."));
function openNameManager(ctx) {
  let doc = ctx.host.ownerDocument, filter = select(ctx, FILTERS, "all"), box = el(ctx, "div", "xve-results"), table = doc.createElement("table");
  box.append(table);
  let newButton = button(ctx, "New..."), editButton = button(ctx, "Edit..."), deleteButton = button(ctx, "Delete"), selected2, sync = () => {
    let editable = !!selected2 && !ctx.readOnly();
    editButton.disabled = !editable, deleteButton.disabled = !editable, newButton.disabled = ctx.readOnly();
  }, render = () => {
    let workbook = ctx.workbook();
    table.replaceChildren();
    let head = table.createTHead().insertRow();
    for (let label of ["Name", "Value", "Refers To", "Scope", "Comment"]) {
      let th = doc.createElement("th");
      th.scope = "col", th.textContent = ctx.t(label), head.append(th);
    }
    let body = table.createTBody(), names = visibleNames(workbook?.definedNames ?? []);
    selected2 && !names.includes(selected2) && (selected2 = void 0);
    for (let name of names) {
      let value = nameValue(ctx, name), kind = filter.value;
      if (kind === "worksheet" && name.localSheet === void 0 || kind === "workbook" && name.localSheet !== void 0 || kind === "errors" && !value.error || kind === "noErrors" && value.error) continue;
      let tr = body.insertRow();
      tr.tabIndex = 0, tr.dataset.name = name.name, name === selected2 && tr.setAttribute("aria-selected", "true");
      let scope = name.localSheet === void 0 ? ctx.t("Workbook") : workbook?.sheets[name.localSheet]?.name ?? "", refersTo = formulaShown(ctx, name.formula, ctx.selection.get().active);
      for (let text3 of [name.name, value.text, refersTo, scope, name.comment ?? ""])
        tr.insertCell().textContent = text3;
      let pick = () => {
        selected2 = name;
        for (let other of body.rows) other.removeAttribute("aria-selected");
        tr.setAttribute("aria-selected", "true"), sync();
      };
      tr.addEventListener("click", pick), tr.addEventListener("focus", pick), tr.addEventListener("dblclick", () => editButton.click()), tr.addEventListener("keydown", (event) => {
        let to = event.key === "ArrowDown" ? tr.nextElementSibling : event.key === "ArrowUp" ? tr.previousElementSibling : null;
        to instanceof doc.defaultView.HTMLElement ? (event.preventDefault(), to.focus()) : event.key === "Delete" && deleteButton.click();
      });
    }
    sync();
  };
  return filter.addEventListener("change", render), newButton.addEventListener("click", async () => {
    await ctx.dialogs.open("define-name"), render();
  }), editButton.addEventListener("click", async () => {
    if (!selected2) return;
    let props2 = { name: selected2.name };
    selected2.localSheet !== void 0 && (props2.localSheet = selected2.localSheet), await ctx.dialogs.open("define-name", props2), render();
  }), deleteButton.addEventListener("click", () => {
    let session = ctx.session();
    !selected2 || !session || ctx.readOnly() || (session.deleteDefinedName(selected2.name, selected2.localSheet), selected2 = void 0, render());
  }), render(), showDialog(ctx, {
    name: "name-manager",
    heading: "Name Manager",
    wide: true,
    okLabel: null,
    buttons: [newButton, editButton, deleteButton],
    body: [field(ctx, "Filter", filter), box],
    opened: () => (table.tBodies[0]?.rows[0] ?? newButton).focus()
  });
}
function sheetStats(ws) {
  let cells = 0, formulas = 0;
  for (let row2 of ws.rows.values())
    for (let cell of row2.values())
      cell.formula !== void 0 && formulas++, (cell.formula !== void 0 || cell.value !== null && cell.value !== "") && cells++;
  return {
    cells,
    formulas,
    tables: ws.tables.length,
    charts: ws.drawings.filter((d) => d.kind === "chart").length,
    images: ws.drawings.filter((d) => d.kind === "image").length,
    comments: ws.comments.length
  };
}
function statsTable(ctx, rows) {
  let table = ctx.host.ownerDocument.createElement("table");
  table.className = "xve-stats";
  let body = table.createTBody();
  for (let [label, value] of rows) {
    let tr = body.insertRow(), th = ctx.host.ownerDocument.createElement("th");
    th.scope = "row", th.textContent = ctx.t(label), tr.append(th), tr.insertCell().textContent = String(value);
  }
  return table;
}
function openStatistics(ctx) {
  let workbook = ctx.workbook();
  if (!workbook) return Promise.resolve(void 0);
  let ws = workbook.sheets[ctx.activeSheet()], current = ws ? sheetStats(ws) : void 0, used = ws ? usedRange(ws) : void 0, all = workbook.sheets.map(sheetStats), sum = (key) => all.reduce((n, s) => n + s[key], 0), body = [];
  if (current && ws) {
    let title = el(ctx, "p", "xve-note");
    title.textContent = ctx.t("Current sheet: {name}", { name: ws.name }), body.push(
      fieldset(
        ctx,
        "Current sheet",
        title,
        statsTable(ctx, [
          ["End of sheet", used ? formatAddress(used.end) : "A1"],
          ["Cells with data", current.cells],
          ["Tables", current.tables],
          ["Formulas", current.formulas],
          ["Charts", current.charts],
          ["Images", current.images],
          ["Notes", current.comments]
        ])
      )
    );
  }
  return body.push(
    fieldset(
      ctx,
      "Workbook",
      statsTable(ctx, [
        ["Sheets", workbook.sheets.length],
        ["Cells with data", sum("cells")],
        ["Tables", sum("tables")],
        ["Formulas", sum("formulas")],
        ["Charts", sum("charts")],
        ["Images", sum("images")],
        ["Notes", sum("comments")]
      ])
    )
  ), showDialog(ctx, {
    name: "workbook-statistics",
    heading: "Workbook Statistics",
    okLabel: null,
    body
  });
}

// src/xlsx/dialogs/register-navigation.ts
var obj = (props2) => props2 && typeof props2 == "object" ? props2 : {};
function registerNavigationDialogs(ctx) {
  let d = ctx.dialogs;
  d.register("find-replace", (c, p) => openFindReplace(c, obj(p))), d.register("evaluate-formula", (c) => openEvaluateFormula(c)), d.register("error-checking", (c) => openErrorChecking(c)), d.register("go-to", (c) => openGoTo(c)), d.register("go-to-special", (c) => openGoToSpecial(c)), d.register("insert-function", (c, p) => openInsertFunction(c, obj(p))), d.register("name-manager", (c) => openNameManager(c)), d.register("define-name", (c, p) => openDefineName(c, obj(p))), d.register("create-names", (c) => openCreateNames(c)), d.register("workbook-statistics", (c) => openStatistics(c)), d.register("shortcut-help", (c) => openShortcutHelp(c)), d.register("feature-status", (c) => openFeatureStatus(c));
}
function operand(text3) {
  let value = text3.trim();
  return value.startsWith("=") ? value.slice(1) : value !== "" && Number.isFinite(Number(value)) || /^".*"$/.test(value) ? value : `"${value.replace(/"/g, '""')}"`;
}
function operandText(formula) {
  if (formula === void 0) return "";
  if (Number.isFinite(Number(formula)) && formula.trim() !== "") return formula;
  let quoted = /^"(.*)"$/.exec(formula);
  return quoted ? (quoted[1] ?? "").replace(/""/g, '"') : `=${formula}`;
}
function parseRefs(text3) {
  let parts = text3.replace(/^=/, "").split(/[\s,;]+/).map((p) => p.replace(/^.*!/, "").replace(/\$/g, "")).filter(Boolean);
  if (!parts.length) return;
  let out = [];
  for (let part of parts) {
    let r = parseRange(part);
    if (!r) return;
    out.push(r);
  }
  return out;
}
var formatRefs = (ranges) => ranges.map((r) => formatRange(r).replace(/([A-Z]+)(\d+)/g, "$$$1$$$2")).join(" "), OPERATORS = [
  ["between", "between"],
  ["notBetween", "not between"],
  ["equal", "equal to"],
  ["notEqual", "not equal to"],
  ["greaterThan", "greater than"],
  ["lessThan", "less than"],
  ["greaterThanOrEqual", "greater than or equal to"],
  ["lessThanOrEqual", "less than or equal to"]
], TIME_PERIOD_LABELS = [
  ["yesterday", "Yesterday"],
  ["today", "Today"],
  ["tomorrow", "Tomorrow"],
  ["last7Days", "In the last 7 days"],
  ["lastWeek", "Last week"],
  ["thisWeek", "This week"],
  ["nextWeek", "Next week"],
  ["lastMonth", "Last month"],
  ["thisMonth", "This month"],
  ["nextMonth", "Next month"]
];
function describeRule(ctx, rule2) {
  let t = ctx.t;
  switch (rule2.type) {
    case "cellIs": {
      let op2 = OPERATORS.find(([o]) => o === rule2.operator)?.[1] ?? rule2.operator, values = rule2.formulas.map(operandText).join(` ${t("and")} `);
      return `${t("Cell Value")} ${t(op2)} ${values}`;
    }
    case "expression":
      return `${t("Formula:")} =${rule2.formula}`;
    case "colorScale":
      return t(rule2.colors.length === 3 ? "Graded Color Scale (3)" : "Graded Color Scale (2)");
    case "dataBar":
      return t("Data Bar");
    case "iconSet":
      return `${t("Icon Set")} (${rule2.iconSet})`;
    case "top10":
      return t(
        rule2.bottom ? rule2.percent ? "Bottom {n}%" : "Bottom {n}" : rule2.percent ? "Top {n}%" : "Top {n}",
        { n: rule2.rank }
      );
    case "aboveAverage":
      return t(
        rule2.below ? rule2.equalAverage ? "Equal to or Below Average" : "Below Average" : rule2.equalAverage ? "Equal to or Above Average" : "Above Average"
      );
    case "duplicateValues":
      return t("Duplicate Values");
    case "uniqueValues":
      return t("Unique Values");
    case "containsBlanks":
      return t("Cell contains a blank value");
    case "notContainsBlanks":
      return t("Cell does not contain a blank value");
    case "containsErrors":
      return t("Cell contains an error");
    case "notContainsErrors":
      return t("Cell does not contain an error");
    case "containsText":
      return t('Cell Value contains "{text}"', { text: rule2.text });
    case "notContainsText":
      return t('Cell Value does not contain "{text}"', { text: rule2.text });
    case "beginsWith":
      return t('Cell Value begins with "{text}"', { text: rule2.text });
    case "endsWith":
      return t('Cell Value ends with "{text}"', { text: rule2.text });
    case "timePeriod": {
      let label = TIME_PERIOD_LABELS.find(([p]) => p === rule2.timePeriod)?.[1];
      return `${t("Dates Occurring")}: ${t(label ?? rule2.timePeriod)}`;
    }
  }
}
function previewBox(ctx) {
  let box = el(ctx, "div", "xve-sample xve-cf-preview");
  return box.setAttribute("aria-label", ctx.t("Preview")), box.textContent = ctx.t("AaBbCcYyZz"), {
    element: box,
    show(input) {
      if (box.removeAttribute("style"), !!input) {
        if ("type" in input) {
          let rule2 = input;
          if (rule2.type === "colorScale") {
            let stops = rule2.colors.map((c) => `#${(c.rgb ?? "FFFFFF").slice(-6)}`).join(",");
            box.setAttribute("style", `background:linear-gradient(90deg,${stops})`);
            return;
          }
          if (rule2.type === "dataBar") {
            let c = `#${(rule2.color.rgb ?? "638EC6").slice(-6)}`;
            box.setAttribute("style", `background:linear-gradient(90deg,${c},#ffffff)`);
            return;
          }
          if (rule2.type === "iconSet") return;
          box.setAttribute("style", dxfCss(rule2.style));
          return;
        }
        box.setAttribute("style", dxfCss(input));
      }
    }
  };
}
async function customFormat(ctx, dxf) {
  let result = await ctx.dialogs.open("format-cells", {
    dxf: structuredClone(dxf)
  });
  return result && typeof result == "object" ? result : void 0;
}
var hasStyle = (rule2) => "style" in rule2, hasStopIfTrue = (rule2) => rule2.type === "cellIs" || rule2.type === "expression";

// src/xlsx/dialogs/cf-rule-panels.ts
var panel2 = (ctx, ...children) => {
  let div = el(ctx, "div", "xve-cf-panel");
  return div.append(...children), div;
}, TEXT_OPS = [
  ["containsText", "containing"],
  ["notContainsText", "not containing"],
  ["beginsWith", "beginning with"],
  ["endsWith", "ending with"]
];
function containsPanel(ctx, base = { row: 0, col: 0 }) {
  let shown3 = (formula) => {
    let value = operandText(formula);
    return value.startsWith("=") && formula !== void 0 ? formulaShown(ctx, formula, base) : value;
  }, typed = (text3) => text3.trim().startsWith("=") ? formulaTyped(ctx, text3, base) : operand(text3), what = select(
    ctx,
    [
      ["cellIs", "Cell Value"],
      ["text", "Specific Text"],
      ["timePeriod", "Dates Occurring"],
      ["containsBlanks", "Blanks"],
      ["notContainsBlanks", "No Blanks"],
      ["containsErrors", "Errors"],
      ["notContainsErrors", "No Errors"]
    ],
    "cellIs"
  ), op2 = select(ctx, OPERATORS, "between"), textOp = select(ctx, TEXT_OPS, "containsText"), v1 = textInput(ctx), v2 = textInput(ctx), textValue = textInput(ctx), period = select(ctx, TIME_PERIOD_LABELS, "yesterday"), f1 = field(ctx, "Value", v1), f2 = field(ctx, "and", v2), fOp = field(ctx, "Operator", op2), fTextOp = field(ctx, "Text operator", textOp), fText = field(ctx, "Text", textValue), fPeriod = field(ctx, "Date", period), sync = () => {
    let cell = what.value === "cellIs", text3 = what.value === "text";
    fOp.hidden = !cell, f1.hidden = !cell, f2.hidden = !cell || op2.value !== "between" && op2.value !== "notBetween", fTextOp.hidden = !text3, fText.hidden = !text3, fPeriod.hidden = what.value !== "timePeriod";
  };
  return what.addEventListener("change", sync), op2.addEventListener("change", sync), sync(), {
    element: panel2(
      ctx,
      text2(ctx, "Format only cells with:"),
      field(ctx, "Cells with", what),
      fOp,
      f1,
      f2,
      fTextOp,
      fText,
      fPeriod
    ),
    styled: true,
    load(rule2) {
      rule2.type === "cellIs" ? (what.value = "cellIs", op2.value = rule2.operator, v1.value = shown3(rule2.formulas[0]), v2.value = shown3(rule2.formulas[1])) : rule2.type === "containsText" || rule2.type === "notContainsText" || rule2.type === "beginsWith" || rule2.type === "endsWith" ? (what.value = "text", textOp.value = rule2.type, textValue.value = rule2.text) : rule2.type === "timePeriod" ? (what.value = "timePeriod", period.value = rule2.timePeriod) : what.value = rule2.type, sync();
    },
    read(style2) {
      if (what.value === "cellIs") {
        let two = op2.value === "between" || op2.value === "notBetween";
        if (!v1.value.trim()) return { error: "Enter a value.", control: v1 };
        if (two && !v2.value.trim()) return { error: "Enter a value.", control: v2 };
        let formulas = two ? [typed(v1.value), typed(v2.value)] : [typed(v1.value)];
        return {
          type: "cellIs",
          operator: op2.value,
          formulas,
          style: style2,
          priority: 1
        };
      }
      return what.value === "text" ? textValue.value ? {
        type: textOp.value,
        text: textValue.value,
        style: style2,
        priority: 1
      } : { error: "Enter a value.", control: textValue } : what.value === "timePeriod" ? { type: "timePeriod", timePeriod: TIME_PERIOD_LABELS.find(([p]) => p === period.value)?.[0] ?? "today", style: style2, priority: 1 } : { type: what.value, style: style2, priority: 1 };
    },
    focus: () => what.focus()
  };
}
function text2(ctx, key) {
  let p = el(ctx, "p", "xve-field-label");
  return p.textContent = ctx.t(key), p;
}
function topPanel(ctx) {
  let side = select(
    ctx,
    [
      ["top", "Top"],
      ["bottom", "Bottom"]
    ],
    "top"
  ), rank = numberInput(ctx, 10, 1, 1e3), percent = checkbox(ctx, "% of the selected range");
  return {
    element: panel2(
      ctx,
      text2(ctx, "Format values that rank in the:"),
      row(ctx, field(ctx, "Rank", side), field(ctx, "Count", rank)),
      percent.wrapper
    ),
    styled: true,
    load(rule2) {
      rule2.type === "top10" && (side.value = rule2.bottom ? "bottom" : "top", rank.value = String(rule2.rank), percent.input.checked = !!rule2.percent);
    },
    read(style2) {
      let n = Number(rank.value), max = percent.input.checked ? 100 : 1e3;
      if (!Number.isInteger(n) || n < 1 || n > max)
        return {
          error: "Enter a whole number between {min} and {max}.",
          control: rank,
          vars: { min: 1, max }
        };
      let rule2 = { type: "top10", rank: n, style: style2, priority: 1 };
      return side.value === "bottom" && (rule2.bottom = true), percent.input.checked && (rule2.percent = true), rule2;
    },
    focus: () => side.focus()
  };
}
function averagePanel(ctx) {
  let which = select(
    ctx,
    [
      ["above", "above"],
      ["below", "below"],
      ["equalAbove", "equal or above"],
      ["equalBelow", "equal or below"]
    ],
    "above"
  );
  return {
    element: panel2(
      ctx,
      field(ctx, "Format values that are:", which),
      text2(ctx, "the average for the selected range")
    ),
    styled: true,
    load(rule2) {
      rule2.type === "aboveAverage" && (which.value = rule2.equalAverage ? rule2.below ? "equalBelow" : "equalAbove" : rule2.below ? "below" : "above");
    },
    read(style2) {
      let rule2 = { type: "aboveAverage", style: style2, priority: 1 };
      return which.value.toLowerCase().includes("below") && (rule2.below = true), which.value.startsWith("equal") && (rule2.equalAverage = true), rule2;
    },
    focus: () => which.focus()
  };
}
function uniquePanel(ctx) {
  let which = select(
    ctx,
    [
      ["duplicateValues", "duplicate"],
      ["uniqueValues", "unique"]
    ],
    "duplicateValues"
  );
  return {
    element: panel2(
      ctx,
      field(ctx, "Format all:", which),
      text2(ctx, "values in the selected range")
    ),
    styled: true,
    load(rule2) {
      (rule2.type === "duplicateValues" || rule2.type === "uniqueValues") && (which.value = rule2.type);
    },
    read: (style2) => ({ type: which.value, style: style2, priority: 1 }),
    focus: () => which.focus()
  };
}
function formulaPanel(ctx, base = { row: 0, col: 0 }) {
  let input = textInput(ctx);
  return {
    element: panel2(ctx, field(ctx, "Format values where this formula is true:", input)),
    styled: true,
    load(rule2) {
      rule2.type === "expression" && (input.value = formulaShown(ctx, rule2.formula, base));
    },
    read(style2) {
      let formula = formulaTyped(ctx, input.value, base);
      return formula ? { type: "expression", formula, style: style2, priority: 1 } : { error: "Enter a formula.", control: input };
    },
    focus: () => input.focus()
  };
}
var TYPES2 = [
  ["min", "Lowest Value"],
  ["max", "Highest Value"],
  ["num", "Number"],
  ["percent", "Percent"],
  ["percentile", "Percentile"],
  ["formula", "Formula"]
], hex = (c, fallback) => `#${(c?.rgb ?? fallback).slice(-6)}`, argb = (css2) => ({ rgb: `FF${css2.replace("#", "").toUpperCase()}` });
function point(ctx, label, types, initial, color) {
  let type = select(
    ctx,
    TYPES2.filter(([t]) => types.includes(t)),
    initial
  ), value = textInput(ctx), pick = el(ctx, "input", "xve-input");
  pick.type = "color", pick.value = color ?? "#000000";
  let fields = [
    field(ctx, `${label} type`, type),
    field(ctx, `${label} value`, value)
  ];
  color && fields.push(field(ctx, `${label} color`, pick));
  let sync = () => {
    value.disabled = type.value === "min" || type.value === "max";
  };
  return type.addEventListener("change", sync), sync(), { element: row(ctx, ...fields), type, value, color: pick };
}
var readPoint = (p) => {
  let type = p.type.value;
  if (type === "min" || type === "max") return { type };
  let raw = p.value.value.trim().replace(/^=/, "");
  return raw ? type !== "formula" && !Number.isFinite(Number(raw)) ? { error: "Enter a valid number.", control: p.value } : { type, value: raw } : { error: "Enter a value.", control: p.value };
}, loadPoint = (p, cfvo, color) => {
  cfvo && (p.type.value = cfvo.type, p.value.value = cfvo.value ?? "", p.type.dispatchEvent(new Event("change"))), color && (p.color.value = hex(color, "000000"));
};
function valuesPanel(ctx, base = { row: 0, col: 0 }) {
  let loadAt = (p, cfvo, color) => loadPoint(
    p,
    cfvo?.type === "formula" && cfvo.value ? { ...cfvo, value: formulaShown(ctx, cfvo.value, base).slice(1) } : cfvo,
    color
  ), readAt = (p) => {
    let read = readPoint(p);
    return "type" in read && read.type === "formula" && read.value ? { ...read, value: formulaTyped(ctx, read.value, base) } : read;
  }, style2 = select(
    ctx,
    [
      ["2color", "2-Color Scale"],
      ["3color", "3-Color Scale"],
      ["dataBar", "Data Bar"],
      ["iconSet", "Icon Set"]
    ],
    "2color"
  ), all = ["min", "max", "num", "percent", "percentile", "formula"], min = point(
    ctx,
    "Minimum",
    ["min", "num", "percent", "percentile", "formula"],
    "min",
    "#F8696B"
  ), mid = point(
    ctx,
    "Midpoint",
    ["num", "percent", "percentile", "formula"],
    "percentile",
    "#FFEB84"
  );
  mid.value.value = "50";
  let max = point(
    ctx,
    "Maximum",
    ["max", "num", "percent", "percentile", "formula"],
    "max",
    "#63BE7B"
  ), bar = el(ctx, "input", "xve-input");
  bar.type = "color", bar.value = "#638EC6";
  let barField = field(ctx, "Bar color", bar), iconSet = select(ctx, ICON_SETS, "3Arrows"), reverse = checkbox(ctx, "Reverse Icon Order"), iconOnly = checkbox(ctx, "Show Icon Only"), iconRows = el(ctx, "div", "xve-cf-icons"), icons = [], buildIcons = () => {
    let n = iconCount(iconSet.value);
    icons = iconThresholds(n).slice(1).map((cfvo, i) => {
      let p = point(
        ctx,
        `Icon ${i + 2}`,
        all.filter((t) => t !== "min" && t !== "max"),
        "percent"
      );
      return p.value.value = cfvo.value ?? "", p;
    }), iconRows.replaceChildren(...icons.map((p) => p.element));
  };
  iconSet.addEventListener("change", buildIcons), buildIcons();
  let iconFields = el(ctx, "div");
  iconFields.append(field(ctx, "Icon Style", iconSet), reverse.wrapper, iconOnly.wrapper, iconRows);
  let sync = () => {
    let v = style2.value;
    min.element.hidden = v === "iconSet", max.element.hidden = v === "iconSet", mid.element.hidden = v !== "3color", barField.hidden = v !== "dataBar", iconFields.hidden = v !== "iconSet";
    for (let p of [min, max]) {
      let colorField = p.color.closest("label");
      colorField && (colorField.hidden = v === "dataBar");
    }
  };
  style2.addEventListener("change", sync), sync();
  let element = el(ctx, "div", "xve-cf-panel");
  return element.append(
    field(ctx, "Format Style", style2),
    min.element,
    mid.element,
    max.element,
    barField,
    iconFields
  ), {
    element,
    styled: false,
    load(rule2) {
      if (rule2.type === "colorScale") {
        let three = rule2.colors.length >= 3;
        style2.value = three ? "3color" : "2color", loadAt(min, rule2.thresholds[0], rule2.colors[0]), three && loadAt(mid, rule2.thresholds[1], rule2.colors[1]), loadAt(max, rule2.thresholds[three ? 2 : 1], rule2.colors[three ? 2 : 1]);
      } else rule2.type === "dataBar" ? (style2.value = "dataBar", loadAt(min, rule2.min), loadAt(max, rule2.max), bar.value = hex(rule2.color, "638EC6")) : rule2.type === "iconSet" && (style2.value = "iconSet", iconSet.value = rule2.iconSet, buildIcons(), rule2.thresholds.slice(1).forEach((cfvo, i) => {
        let p = icons[i];
        p && loadAt(p, cfvo);
      }), reverse.input.checked = !!rule2.reverse, iconOnly.input.checked = rule2.showValue === false);
      sync();
    },
    read() {
      let v = style2.value;
      if (v === "iconSet") {
        let thresholds2 = [{ type: "percent", value: "0" }];
        for (let p of icons) {
          let r = readAt(p);
          if ("error" in r) return r;
          thresholds2.push(r);
        }
        let rule2 = {
          type: "iconSet",
          iconSet: iconSet.value,
          thresholds: thresholds2,
          priority: 1
        };
        return reverse.input.checked && (rule2.reverse = true), iconOnly.input.checked && (rule2.showValue = false), rule2;
      }
      let points = v === "3color" ? [min, mid, max] : [min, max], thresholds = [];
      for (let p of points) {
        let r = readAt(p);
        if ("error" in r) return r;
        thresholds.push(r);
      }
      return v === "dataBar" ? {
        type: "dataBar",
        min: thresholds[0],
        max: thresholds[1],
        color: argb(bar.value),
        priority: 1
      } : {
        type: "colorScale",
        thresholds,
        colors: points.map((p) => argb(p.color.value)),
        priority: 1
      };
    },
    focus: () => style2.focus()
  };
}

// src/xlsx/dialogs/cf-rule.ts
var KINDS = [
  ["values", "Format all cells based on their values"],
  ["contains", "Format only cells that contain"],
  ["top", "Format only top or bottom ranked values"],
  ["average", "Format only values that are above or below average"],
  ["unique", "Format only unique or duplicate values"],
  ["formula", "Use a formula to determine which cells to format"]
];
function kindOf(rule2) {
  switch (rule2.type) {
    case "colorScale":
    case "dataBar":
    case "iconSet":
      return "values";
    case "top10":
      return "top";
    case "aboveAverage":
      return "average";
    case "duplicateValues":
    case "uniqueValues":
      return "unique";
    case "expression":
      return "formula";
    default:
      return "contains";
  }
}
function editRuleDialog(ctx, initial) {
  let ranges = initial?.ranges ?? target(ctx)?.ranges ?? [], anchor = rangesAnchor(ranges), panels = {
    values: valuesPanel(ctx, anchor),
    contains: containsPanel(ctx, anchor),
    top: topPanel(ctx),
    average: averagePanel(ctx),
    unique: uniquePanel(ctx),
    formula: formulaPanel(ctx, anchor)
  }, style2 = initial && hasStyle(initial.rule) ? structuredClone(initial.rule.style) : {}, kind = initial ? kindOf(initial.rule) : "values", preview = previewBox(ctx), formatButton = button(ctx, "Format..."), formatRow = row(ctx, preview.element, formatButton), description = el(ctx, "div", "xve-cf-description");
  description.append(...Object.values(panels).map((p) => p.element), formatRow);
  let show = (next) => {
    kind = next;
    for (let [k, p] of Object.entries(panels)) p.element.hidden = k !== next;
    formatRow.hidden = !panels[next].styled, preview.show(style2);
  }, types = listBox(ctx, "Select a Rule Type:", (value) => show(value));
  return types.setItems(KINDS.map(([k, label]) => [k, ctx.t(label)])), initial && panels[kind].load(initial.rule), types.select(kind), show(kind), formatButton.addEventListener("click", async () => {
    let chosen = await customFormat(ctx, style2);
    chosen && (style2 = chosen, preview.show(style2));
  }), showDialog(ctx, {
    name: "cf-rule",
    heading: initial ? "Edit Formatting Rule" : "New Formatting Rule",
    wide: true,
    body: [
      text(ctx, "Select a Rule Type:", "xve-field-label"),
      types.element,
      text(ctx, "Edit the Rule Description:", "xve-field-label"),
      description
    ],
    opened: () => types.element.focus(),
    submit: () => {
      let read = panels[kind].read(structuredClone(style2));
      return "error" in read ? invalid(ctx, read.control, read.error, read.vars) : { rule: keepExtras(read, initial?.rule), ranges };
    }
  });
}
function keepExtras(rule2, original) {
  if (!original) return rule2;
  rule2.priority = original.priority, rule2.type === "dataBar" && original.type === "dataBar" && (original.extensionId && (rule2.extensionId = original.extensionId), original.showValue !== void 0 && (rule2.showValue = original.showValue));
  let stops = (r) => r.type === "cellIs" || r.type === "expression" || r.type === "timePeriod";
  return stops(rule2) && stops(original) && original.stopIfTrue && (rule2.stopIfTrue = true), rule2;
}
async function cfRuleDialog(ctx, props2) {
  let t = target(ctx);
  if (!t) return;
  let at = props2, format2 = at?.format !== void 0 ? t.ws.conditionalFormats[at.format] : void 0, existing = format2 && at?.rule !== void 0 ? format2.rules[at.rule] : void 0;
  if (format2 && existing && at?.format !== void 0 && at.rule !== void 0) {
    let result2 = await editRuleDialog(ctx, { rule: existing, ranges: format2.ranges });
    if (!result2) return;
    let next = structuredClone(format2);
    return next.rules[at.rule] = result2.rule, t.session.replaceConditionalFormat(t.sheet, at.format, next), result2;
  }
  let result = await editRuleDialog(ctx);
  if (result)
    return t.session.addConditionalFormat(t.sheet, { ranges: result.ranges, rules: [result.rule] }), result;
}

// src/xlsx/dialogs/cf-manager.ts
function stageRules(formats) {
  return formats.flatMap(
    (cf) => cf.rules.map((rule2) => ({ rule: structuredClone(rule2), ranges: structuredClone(cf.ranges) }))
  ).sort((a, b) => a.rule.priority - b.rule.priority);
}
function unstageRules(entries) {
  return entries.map((entry, i) => ({
    ranges: entry.ranges,
    rules: [{ ...entry.rule, priority: i + 1 }]
  }));
}
function cfManagerDialog(ctx) {
  let t = target(ctx);
  if (!t) return Promise.resolve(void 0);
  let entries = stageRules(t.ws.conditionalFormats), selected2 = entries.length ? 0 : -1, scope = select(
    ctx,
    [
      ["selection", "Current Selection"],
      ["sheet", "This Worksheet"]
    ],
    "selection"
  ), table = el(ctx, "table");
  table.setAttribute("role", "grid"), table.setAttribute("aria-label", ctx.t("Rules")), table.tabIndex = 0;
  let wrap = el(ctx, "div", "xve-results");
  wrap.append(table);
  let appliesInputs = [], visible = () => entries.flatMap(
    (e, i) => scope.value === "sheet" || e.ranges.some((r) => t.ranges.some((s) => rangesIntersect(r, s))) ? [i] : []
  ), render = () => {
    appliesInputs.length = 0;
    let head = el(ctx, "tr");
    for (let key of ["Rule (applied in order shown)", "Format", "Applies to", "Stop If True"]) {
      let th = el(ctx, "th");
      th.textContent = ctx.t(key), head.append(th);
    }
    let rows = visible().map((i) => {
      let entry = entries[i], tr = el(ctx, "tr");
      tr.dataset.index = String(i), tr.setAttribute("aria-selected", String(i === selected2)), tr.addEventListener("click", (event) => {
        if (selected2 === i || event.target.tagName === "INPUT") {
          selected2 = i;
          for (let other of table.querySelectorAll("tr[data-index]"))
            other.setAttribute("aria-selected", String(other === tr));
          return;
        }
        selected2 = i, render();
      });
      let desc = el(ctx, "td");
      desc.textContent = describeRule(ctx, entry.rule);
      let fmt = el(ctx, "td"), preview = previewBox(ctx);
      preview.show(entry.rule), fmt.append(preview.element);
      let applies = el(ctx, "td"), input = el(ctx, "input", "xve-input");
      input.value = referenceListShown(ctx, formatRefs(entry.ranges).split(" "), " "), input.setAttribute("aria-label", ctx.t("Applies to")), input.dataset.index = String(i), input.addEventListener("change", () => {
        let ranges = parseRefs(referenceListTyped(ctx, input.value, " "));
        ranges && (entry.ranges = ranges);
      }), appliesInputs.push(input), applies.append(input);
      let stop = el(ctx, "td"), box = el(ctx, "input");
      return box.type = "checkbox", box.setAttribute("aria-label", ctx.t("Stop If True")), box.disabled = !hasStopIfTrue(entry.rule), box.checked = hasStopIfTrue(entry.rule) && !!entry.rule.stopIfTrue, box.addEventListener("change", () => {
        hasStopIfTrue(entry.rule) && (box.checked ? entry.rule.stopIfTrue = true : delete entry.rule.stopIfTrue);
      }), stop.append(box), tr.append(desc, fmt, applies, stop), tr;
    });
    table.replaceChildren(head, ...rows);
  }, commitRanges = () => {
    for (let input of appliesInputs) {
      let entry = entries[Number(input.dataset.index)], ranges = parseRefs(referenceListTyped(ctx, input.value, " "));
      if (!ranges)
        return invalid(ctx, input, "The reference is not valid."), false;
      entry && (entry.ranges = ranges);
    }
    return true;
  }, move = (delta) => {
    if (!commitRanges()) return;
    let to = selected2 + delta;
    if (selected2 < 0 || to < 0 || to >= entries.length) return;
    let [entry] = entries.splice(selected2, 1);
    entry && entries.splice(to, 0, entry), selected2 = to, render();
  }, newRule = button(ctx, "New Rule..."), editRule = button(ctx, "Edit Rule..."), deleteRule = button(ctx, "Delete Rule"), duplicate = button(ctx, "Duplicate Rule"), up = button(ctx, "Move Up"), down = button(ctx, "Move Down");
  newRule.addEventListener("click", async () => {
    if (!commitRanges()) return;
    let result = await editRuleDialog(ctx);
    result && (entries.unshift(result), selected2 = 0, render());
  }), editRule.addEventListener("click", async () => {
    if (!commitRanges()) return;
    let entry = entries[selected2];
    if (!entry) return;
    let result = await editRuleDialog(ctx, entry);
    result && (entries[selected2] = result), render();
  }), deleteRule.addEventListener("click", () => {
    selected2 < 0 || (entries.splice(selected2, 1), selected2 = Math.min(selected2, entries.length - 1), render());
  }), duplicate.addEventListener("click", () => {
    if (!commitRanges()) return;
    let entry = entries[selected2];
    entry && (entries.splice(selected2, 0, structuredClone(entry)), render());
  }), up.addEventListener("click", () => move(-1)), down.addEventListener("click", () => move(1)), table.addEventListener("keydown", (event) => {
    if (event.target !== table) return;
    let list = visible(), at = list.indexOf(selected2), next = event.key === "ArrowDown" ? list[at + 1] : event.key === "ArrowUp" ? list[at - 1] : void 0;
    next !== void 0 && (event.preventDefault(), selected2 = next, render());
  }), scope.addEventListener("change", render);
  let apply = () => {
    if (!commitRanges()) return false;
    let formats = unstageRules(entries), current = unstageRules(stageRules(t.ws.conditionalFormats));
    return JSON.stringify(formats) !== JSON.stringify(current) && t.session.batch("Conditional Formatting Rules", () => {
      t.session.clearConditionalFormats(t.sheet);
      for (let format2 of formats) t.session.addConditionalFormat(t.sheet, format2);
      formats.forEach((format2, i) => t.session.replaceConditionalFormat(t.sheet, i, format2));
    }), entries = stageRules(formats), render(), true;
  }, applyButton = button(ctx, "Apply");
  return applyButton.addEventListener("click", () => {
    apply();
  }), render(), showDialog(ctx, {
    name: "cf-manager",
    heading: "Conditional Formatting Rules Manager",
    wide: true,
    body: [
      field(ctx, "Show formatting rules for:", scope),
      row(ctx, newRule, editRule, deleteRule, duplicate, up, down),
      wrap
    ],
    buttons: [applyButton],
    opened: () => scope.focus(),
    submit: () => apply() ? unstageRules(entries) : void 0
  });
}
var SPECS = {
  greaterThan: {
    heading: "Greater Than",
    prompt: "Format cells that are GREATER THAN:",
    inputs: 1
  },
  lessThan: { heading: "Less Than", prompt: "Format cells that are LESS THAN:", inputs: 1 },
  between: { heading: "Between", prompt: "Format cells that are BETWEEN:", inputs: 2 },
  equal: { heading: "Equal To", prompt: "Format cells that are EQUAL TO:", inputs: 1 },
  containsText: {
    heading: "Text That Contains",
    prompt: "Format cells that contain the text:",
    inputs: 1
  },
  timePeriod: {
    heading: "A Date Occurring",
    prompt: "Format cells that contain a date occurring:",
    inputs: 0
  },
  duplicateValues: { heading: "Duplicate Values", prompt: "Format cells that contain:", inputs: 0 },
  top10: {
    heading: "Top 10 Items",
    prompt: "Format cells that rank in the TOP:",
    inputs: 0,
    rank: true
  },
  top10Percent: {
    heading: "Top 10%",
    prompt: "Format cells that rank in the TOP:",
    inputs: 0,
    rank: true
  },
  bottom10: {
    heading: "Bottom 10 Items",
    prompt: "Format cells that rank in the BOTTOM:",
    inputs: 0,
    rank: true
  },
  bottom10Percent: {
    heading: "Bottom 10%",
    prompt: "Format cells that rank in the BOTTOM:",
    inputs: 0,
    rank: true
  },
  aboveAverage: {
    heading: "Above Average",
    prompt: "Format cells that are ABOVE AVERAGE:",
    inputs: 0
  },
  belowAverage: {
    heading: "Below Average",
    prompt: "Format cells that are BELOW AVERAGE:",
    inputs: 0
  }
};
function quickRule(kind, values, style2, extra) {
  switch (kind) {
    case "greaterThan":
    case "lessThan":
    case "equal":
      return {
        type: "cellIs",
        operator: kind,
        formulas: [operand(values[0] ?? "")],
        style: style2,
        priority: 1
      };
    case "between":
      return {
        type: "cellIs",
        operator: "between",
        formulas: [operand(values[0] ?? ""), operand(values[1] ?? "")],
        style: style2,
        priority: 1
      };
    case "containsText":
      return { type: "containsText", text: values[0] ?? "", style: style2, priority: 1 };
    case "timePeriod":
      return { type: "timePeriod", timePeriod: extra.period ?? "today", style: style2, priority: 1 };
    case "duplicateValues":
      return { type: extra.unique ? "uniqueValues" : "duplicateValues", style: style2, priority: 1 };
    case "aboveAverage":
    case "belowAverage":
      return {
        type: "aboveAverage",
        ...kind === "belowAverage" ? { below: true } : {},
        style: style2,
        priority: 1
      };
    default: {
      let rule2 = { type: "top10", rank: extra.rank ?? 10, style: style2, priority: 1 };
      return kind.startsWith("bottom") && (rule2.bottom = true), kind.endsWith("Percent") && (rule2.percent = true), rule2;
    }
  }
}
function cfQuickDialog(ctx, props2) {
  let t = target(ctx), kind = props2?.kind ?? "greaterThan", spec = SPECS[kind];
  if (!t || !spec) return Promise.resolve(void 0);
  let inputs = Array.from({ length: spec.inputs }, () => textInput(ctx)), rank = numberInput(ctx, 10, 1, 1e3), dupSelect = select(
    ctx,
    [
      ["duplicate", "Duplicate"],
      ["unique", "Unique"]
    ],
    "duplicate"
  ), period = select(ctx, TIME_PERIOD_LABELS, "yesterday"), options = HIGHLIGHT_STYLES.map(([id, label]) => [id, label]);
  options.push(["custom", "Custom Format..."]);
  let withSelect = select(ctx, options, "lightRed"), custom, previous = "lightRed";
  withSelect.addEventListener("change", async () => {
    if (withSelect.value !== "custom") {
      previous = withSelect.value;
      return;
    }
    let base = custom ?? HIGHLIGHT_STYLES.find(([id]) => id === previous)?.[2] ?? {}, chosen = await customFormat(ctx, base);
    chosen ? custom = chosen : withSelect.value = previous;
  });
  let controls = [];
  spec.rank && controls.push(field(ctx, spec.prompt.endsWith("TOP:") ? "Top" : "Bottom", rank)), kind === "duplicateValues" && controls.push(field(ctx, "Values", dupSelect)), kind === "timePeriod" && controls.push(field(ctx, "Date", period)), inputs.forEach(
    (input, i) => controls.push(field(ctx, i === 0 ? spec.inputs === 2 ? "From" : "Value" : "and", input))
  );
  let body = [
    text(ctx, spec.prompt, "xve-field-label"),
    row(ctx, ...controls),
    field(ctx, kind.endsWith("Percent") ? "% with" : "with", withSelect)
  ];
  return showDialog(ctx, {
    name: "cf-quick",
    heading: spec.heading,
    body,
    opened: () => (inputs[0] ?? (spec.rank ? rank : kind === "timePeriod" ? period : withSelect)).focus(),
    submit: () => {
      let empty = inputs.find((i) => !i.value.trim());
      if (empty) return invalid(ctx, empty, "Enter a value.");
      let n = Number(rank.value);
      if (spec.rank && (!Number.isInteger(n) || n < 1 || n > (kind.endsWith("Percent") ? 100 : 1e3)))
        return invalid(ctx, rank, "Enter a whole number between {min} and {max}.", {
          min: 1,
          max: kind.endsWith("Percent") ? 100 : 1e3
        });
      let style2 = withSelect.value === "custom" && custom ? custom : HIGHLIGHT_STYLES.find(([id]) => id === withSelect.value)?.[2] ?? HIGHLIGHT_STYLES[0][2], rule2 = quickRule(
        kind,
        inputs.map((i) => i.value),
        structuredClone(style2),
        {
          rank: n,
          unique: dupSelect.value === "unique",
          period: TIME_PERIOD_LABELS.find(([p]) => p === period.value)?.[0] ?? "today"
        }
      );
      return t.session.addConditionalFormat(t.sheet, { ranges: t.ranges, rules: [rule2] }), rule2;
    }
  });
}
var ALLOW = [
  ["none", "Any value"],
  ["whole", "Whole number"],
  ["decimal", "Decimal"],
  ["list", "List"],
  ["date", "Date"],
  ["time", "Time"],
  ["textLength", "Text length"],
  ["custom", "Custom"]
], STYLES2 = [
  ["stop", "Stop"],
  ["warning", "Warning"],
  ["information", "Information"]
];
function shown(type, formula, date1904) {
  if (formula === void 0) return "";
  let n = Number(formula);
  if (formula.trim() !== "" && Number.isFinite(n))
    return type === "date" ? formatValue(n, "m/d/yyyy", { date1904 }).text : type === "time" ? formatValue(n, "h:mm:ss").text : formula;
  if (type === "list") {
    let quoted = /^"(.*)"$/.exec(formula);
    return quoted ? quoted[1] ?? "" : `=${formula}`;
  }
  return `=${formula}`;
}
function stored(type, text3, date1904) {
  let value = text3.trim();
  if (!value) return;
  if (value.startsWith("=")) return value.slice(1);
  if (type === "list") return `"${value.replace(/"/g, "")}"`;
  if (type === "custom") return value;
  let parsed = parseCellInput(value, { date1904 }).value;
  return typeof parsed == "number" ? String(parsed) : void 0;
}
function dataValidationDialog(ctx) {
  let t = target(ctx);
  if (!t) return Promise.resolve(void 0);
  let current = validationAt(t.workbook, t.sheet, t.active.row, t.active.col), { date1904 } = t.workbook, shownBase = rangesAnchor(current?.ranges.length ? current.ranges : t.ranges), typedBase = rangesAnchor(t.ranges), show = (type, formula2) => {
    let text3 = shown(type, formula2, date1904);
    return text3.startsWith("=") ? formulaShown(ctx, text3.slice(1), shownBase) : text3;
  }, store = (type, text3) => {
    let value = stored(type, text3, date1904);
    return value !== void 0 && text3.trim().startsWith("=") ? formulaTyped(ctx, value, typedBase) : value;
  }, allow = select(ctx, ALLOW, current?.type ?? "none"), operator = select(ctx, OPERATORS, current?.operator ?? "between"), min = textInput(ctx), max = textInput(ctx), source = textInput(ctx), formula = textInput(ctx), ignoreBlank = checkbox(ctx, "Ignore blank", current?.allowBlank ?? true), dropDown = checkbox(ctx, "In-cell dropdown", current?.showDropDown ?? true), fOperator = field(ctx, "Data:", operator), fMin = field(ctx, "Minimum:", min), fMax = field(ctx, "Maximum:", max), fSource = field(ctx, "Source:", source), fFormula = field(ctx, "Formula:", formula), showInput = checkbox(
    ctx,
    "Show input message when cell is selected",
    current?.showInputMessage ?? true
  ), promptTitle = textInput(ctx, current?.promptTitle ?? ""), prompt = textArea(ctx, current?.prompt ?? "", 4), showError = checkbox(
    ctx,
    "Show error alert after invalid data is entered",
    current?.showErrorMessage ?? true
  ), errorStyle = select(ctx, STYLES2, current?.errorStyle ?? "stop"), errorTitle = textInput(ctx, current?.errorTitle ?? ""), error = textArea(ctx, current?.error ?? "", 4), load = (dv) => {
    let type = dv?.type ?? "none";
    allow.value = type, operator.value = dv?.operator ?? "between";
    let first = show(type, dv?.formula1);
    min.value = first, source.value = type === "list" ? first : "", formula.value = type === "custom" ? first : "", max.value = show(type, dv?.formula2);
  }, sync = () => {
    let type = allow.value, ranged = type === "whole" || type === "decimal" || type === "date" || type === "time" || type === "textLength", two = operator.value === "between" || operator.value === "notBetween";
    fOperator.hidden = !ranged, fMin.hidden = !ranged, fMax.hidden = !ranged || !two;
    let minLabel = fMin.querySelector("span");
    minLabel && (minLabel.textContent = ctx.t(two ? "Minimum:" : "Value:")), fSource.hidden = type !== "list", dropDown.wrapper.hidden = type !== "list", fFormula.hidden = type !== "custom", ignoreBlank.input.disabled = type === "none";
  };
  load(current), allow.addEventListener("change", sync), operator.addEventListener("change", sync), sync();
  let pages = tabs(ctx, [
    {
      id: "settings",
      label: "Settings",
      panel: panel(
        ctx,
        field(ctx, "Allow:", allow),
        ignoreBlank.wrapper,
        fOperator,
        fMin,
        fMax,
        fSource,
        dropDown.wrapper,
        fFormula
      )
    },
    {
      id: "input",
      label: "Input Message",
      panel: panel(
        ctx,
        showInput.wrapper,
        field(ctx, "Title:", promptTitle),
        field(ctx, "Input message:", prompt)
      )
    },
    {
      id: "error",
      label: "Error Alert",
      panel: panel(
        ctx,
        showError.wrapper,
        field(ctx, "Style:", errorStyle),
        field(ctx, "Title:", errorTitle),
        field(ctx, "Error message:", error)
      )
    }
  ]), operands = [min, max, source, formula], clearInvalid = () => {
    for (let control of operands) control.removeAttribute("aria-invalid");
  };
  for (let control of operands)
    control.addEventListener("input", () => control.removeAttribute("aria-invalid"));
  let invalidOperand = (control, message) => (pages.show("settings"), invalid(ctx, control, message)), clear = button(ctx, "Clear All");
  clear.addEventListener("click", () => {
    load(void 0), clearInvalid(), ignoreBlank.input.checked = true, dropDown.input.checked = true, showInput.input.checked = true, showError.input.checked = true, errorStyle.value = "stop";
    for (let input of [promptTitle, prompt, errorTitle, error]) input.value = "";
    sync();
  });
  let read = () => {
    let type = allow.value, hasMessages = promptTitle.value || prompt.value || errorTitle.value || error.value;
    if (type === "none" && !hasMessages) return null;
    let dv = { ranges: [], type, allowBlank: ignoreBlank.input.checked };
    if (current?.extensionXml && (dv.extensionXml = current.extensionXml), type === "whole" || type === "decimal" || type === "date" || type === "time" || type === "textLength") {
      let two = operator.value === "between" || operator.value === "notBetween";
      dv.operator = operator.value;
      let f1 = store(type, min.value);
      if (f1 === void 0) return invalidOperand(min, "Enter a valid value.");
      if (dv.formula1 = f1, two) {
        let f2 = store(type, max.value);
        if (f2 === void 0) return invalidOperand(max, "Enter a valid value.");
        dv.formula2 = f2;
      }
    } else if (type === "list") {
      let f1 = store(type, source.value);
      if (f1 === void 0)
        return invalidOperand(source, "The Source currently evaluates to an error.");
      dv.formula1 = f1, dv.showDropDown = dropDown.input.checked;
    } else if (type === "custom") {
      let f1 = store(type, formula.value);
      if (f1 === void 0) return invalidOperand(formula, "Enter a formula.");
      dv.formula1 = f1;
    }
    return dv.showInputMessage = showInput.input.checked, dv.showErrorMessage = showError.input.checked, dv.errorStyle = errorStyle.value, promptTitle.value && (dv.promptTitle = promptTitle.value), prompt.value && (dv.prompt = prompt.value), errorTitle.value && (dv.errorTitle = errorTitle.value), error.value && (dv.error = error.value), dv;
  };
  return showDialog(ctx, {
    name: "data-validation",
    heading: "Data Validation",
    wide: true,
    body: pages.element,
    buttons: [clear],
    opened: () => allow.focus(),
    submit: () => {
      let dv = read();
      if (dv !== void 0)
        return t.session.batch("Data validation", () => {
          for (let range2 of t.ranges) t.session.setDataValidation(t.sheet, dv ?? void 0, range2);
        }), dv;
    }
  });
}
var HYPERLINK_REJECTIONS = {
  empty: "Enter an address.",
  "script-scheme": "Addresses that run scripts (javascript:, vbscript:, data:) are not allowed.",
  "obfuscated-scheme": "This address hides its protocol and is not allowed.",
  "control-characters": "This address contains control characters and is not allowed.",
  "not-openable": "This address uses a protocol that is not allowed."
};
function checkAddress(text3) {
  let value = text3.trim(), href = /^www\./i.test(value) ? `https://${value}` : value, policy = hyperlinkPolicy(href);
  return policy.store ? { href } : { reason: policy.reason ?? "empty" };
}
function splitLocation(location) {
  let match = /^(?:'((?:[^']|'')+)'|([^!]+))!(.*)$/.exec(location);
  return match ? { sheet: (match[1] ?? match[2] ?? "").replace(/''/g, "'"), ref: match[3] ?? "" } : { ref: location };
}
var quoteSheet = (name) => /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`;
function hyperlinkDialog(ctx) {
  let t = target(ctx);
  if (!t) return Promise.resolve(void 0);
  let existing = t.ws.hyperlinks.find(
    (h2) => rangesIntersect(h2.range, { start: t.active, end: t.active })
  ), cell = getCell(t.ws, t.active.row, t.active.col), cellText2 = cell?.value === null || cell?.value === void 0 ? "" : String(cell.value), mail = existing?.target?.toLowerCase().startsWith("mailto:") ? existing.target : void 0, kind = existing?.location ? "place" : mail ? "email" : "web", linkTo = radios(
    ctx,
    "Link to:",
    [
      ["web", "Existing File or Web Page"],
      ["place", "Place in This Document"],
      ["email", "E-mail Address"]
    ],
    kind
  ), display = textInput(ctx, existing?.display ?? cellText2), tooltip2 = textInput(ctx, existing?.tooltip ?? ""), address = textInput(ctx, mail ? "" : existing?.target ?? ""), sheets = t.workbook.sheets.map((s) => [s.name, s.name]), names = t.workbook.definedNames.filter((n) => !n.hidden && !n.name.startsWith("_xlnm.")).map((n) => [`name:${n.name}`, n.name]), loc = existing?.location ? splitLocation(existing.location) : { sheet: t.ws.name, ref: "A1" }, isName = !loc.sheet && names.some(([, n]) => n === loc.ref), place2 = select(
    ctx,
    [...sheets, ...names],
    isName ? `name:${loc.ref}` : loc.sheet ?? t.ws.name,
    true
  ), ref = textInput(ctx, isName ? "" : loc.ref), parsedMail = mail ? /^mailto:([^?]*)(?:\?subject=(.*))?$/i.exec(mail) : null, email = textInput(ctx, parsedMail ? decodeURIComponent(parsedMail[1] ?? "") : ""), subject = textInput(ctx, parsedMail?.[2] ? decodeURIComponent(parsedMail[2]) : ""), pages = {
    web: panel(ctx, field(ctx, "Address:", address)),
    place: panel(
      ctx,
      field(ctx, "Type the cell reference:", ref),
      field(ctx, "Or select a place in this document:", place2)
    ),
    email: panel(ctx, field(ctx, "E-mail address:", email), field(ctx, "Subject:", subject))
  }, sync = () => {
    let v = linkTo.get();
    for (let [k, p] of Object.entries(pages)) p.hidden = k !== v;
    ref.disabled = place2.value.startsWith("name:");
  };
  for (let input of linkTo.inputs) input.addEventListener("change", sync);
  place2.addEventListener("change", sync), sync();
  let removed = false, remove = button(ctx, "Remove Link"), buttons = existing ? [remove] : [], read = () => {
    let link = {}, v = linkTo.get();
    if (v === "web") {
      let checked = checkAddress(address.value);
      if ("reason" in checked) return invalid(ctx, address, HYPERLINK_REJECTIONS[checked.reason]);
      link.target = checked.href;
    } else if (v === "email") {
      let to = email.value.trim().replace(/^mailto:/i, "");
      if (!to || /[\s<>"]/.test(to)) return invalid(ctx, email, "Enter a valid e-mail address.");
      link.target = `mailto:${to}${subject.value.trim() ? `?subject=${encodeURIComponent(subject.value.trim())}` : ""}`;
    } else if (place2.value.startsWith("name:")) link.location = place2.value.slice(5);
    else {
      let r = ref.value.trim().replace(/\$/g, "") || "A1";
      if (!parseAddress(r) && !parseRange(r))
        return invalid(ctx, ref, "The reference is not valid.");
      link.location = `${quoteSheet(place2.value)}!${r.toUpperCase()}`;
    }
    let shown3 = display.value.trim();
    return link.display = shown3 || link.target || link.location || "", tooltip2.value.trim() && (link.tooltip = tooltip2.value.trim()), link;
  };
  return showDialog(
    ctx,
    {
      name: "hyperlink",
      heading: existing ? "Edit Hyperlink" : "Insert Hyperlink",
      wide: true,
      body: [
        linkTo.element,
        field(ctx, "Text to display:", display),
        pages.web,
        pages.place,
        pages.email,
        field(ctx, "ScreenTip:", tooltip2)
      ],
      buttons,
      opened: () => (kind === "web" ? address : kind === "email" ? email : ref).focus(),
      submit: () => {
        let link = read();
        if (link)
          return t.session.batch("Insert link", () => {
            shownChanged(cellText2, display.value) && link.display && t.session.setCellValue(t.sheet, t.active.row, t.active.col, link.display), t.session.setHyperlink(t.sheet, existing?.range ?? t.range, link);
          }), link;
      }
    },
    (open) => {
      remove.addEventListener("click", () => {
        removed || (removed = true, t.session.setHyperlink(t.sheet, existing?.range ?? t.range, void 0), open.close());
      });
    }
  );
}
var shownChanged = (cellText2, display) => cellText2 !== "" && display.trim() !== "" && display.trim() !== cellText2;
var NEW_LIST = "new", allLists = () => [
  ...BUILT_IN_SORT_LISTS.map((items2) => [...items2]),
  ...userSortLists()
];
function sortDialog(ctx) {
  let t = target(ctx);
  if (!t) return Promise.resolve(void 0);
  let region = regionOf(t), header = checkbox(ctx, "My data has headers", guessHeader(t.ws, region)), caseBox = checkbox(ctx, "Case sensitive"), orientation = select(
    ctx,
    [
      ["tb", "Sort top to bottom"],
      ["lr", "Sort left to right"]
    ],
    "tb"
  );
  orientation.setAttribute("aria-label", ctx.t("Orientation"));
  let optionsPanel = row(ctx, caseBox.wrapper, orientation);
  optionsPanel.hidden = true;
  let levels = [], list = el(ctx, "div", "xve-sort-levels"), selected2 = 0, across = () => orientation.value === "lr", choicesCache = /* @__PURE__ */ new Map(), choicesFor = (key) => {
    let id = `${across()}:${header.input.checked}:${key}`, found = choicesCache.get(id);
    if (!found) {
      let workbook = ctx.workbook();
      found = workbook ? sortChoices(
        workbook,
        t.sheet,
        (formula, at) => t.session.calc.evaluate(formula, at),
        region,
        key,
        header.input.checked,
        across()
      ) : { fills: [], noFill: false, fonts: [], icons: [], noIcon: false }, choicesCache.set(id, found);
    }
    return found;
  }, lineOptions = () => {
    let out = [], [from, to] = across() ? [region.start.row, region.end.row] : [region.start.col, region.end.col];
    for (let at = from; at <= to; at++) {
      let head = across() ? getCell(t.ws, at, region.start.col)?.value : getCell(t.ws, region.start.row, at)?.value, named = header.input.checked && head !== null && head !== void 0 && head !== "";
      out.push([
        String(at),
        named ? String(head) : across() ? ctx.t("Row {name}", { name: String(at + 1) }) : ctx.t("Column {name}", { name: columnLabel(at) })
      ]);
    }
    return out;
  }, fill = (sel, options2, raw = false) => {
    let value = sel.value;
    sel.replaceChildren(...options2.map(([v, label]) => new Option(raw ? label : ctx.t(label), v))), options2.some(([v]) => v === value) && (sel.value = value);
  }, refresh = (level) => {
    let on = level.on.value, plain = on === "value", [before, after] = across() ? ["On Left", "On Right"] : ["On Top", "On Bottom"];
    fill(
      level.order,
      plain ? [
        ["asc", "A to Z"],
        ["desc", "Z to A"],
        ["custom", "Custom List..."]
      ] : [
        ["top", before],
        ["bottom", after]
      ]
    ), level.choice.hidden = plain;
    let found = choicesFor(Number(level.column.value));
    on === "cellColor" ? fill(
      level.choice,
      [
        ...found.noFill ? [["", ctx.t("No Cell Color")]] : [],
        ...found.fills.map((c) => [c, c])
      ],
      true
    ) : on === "fontColor" ? fill(
      level.choice,
      found.fonts.map((c) => [c, c === "#000000" ? ctx.t("Automatic") : c]),
      true
    ) : on === "icon" && fill(
      level.choice,
      [
        ...found.noIcon ? [["none", ctx.t("No Cell Icon")]] : [],
        ...found.icons.map((i) => [
          `${i.set}:${i.index}`,
          `${i.set} ${i.index + 1}`
        ])
      ],
      true
    );
    let custom = plain && level.order.value === "custom";
    level.listPick.hidden = !custom, level.listText.hidden = !custom || level.listPick.value !== NEW_LIST;
  }, render = () => {
    list.replaceChildren(
      ...levels.map((level, i) => {
        level.element.setAttribute("aria-selected", String(i === selected2));
        let caption = level.element.querySelector(".xve-sort-caption");
        return caption && (caption.textContent = ctx.t(i === 0 ? "Sort by" : "Then by")), level.element;
      })
    );
  }, addLevel = (col, descending, at = levels.length, from) => {
    let column = select(ctx, lineOptions(), String(col), true);
    column.setAttribute("aria-label", ctx.t(across() ? "Row" : "Column"));
    let on = select(
      ctx,
      [
        ["value", "Cell Values"],
        ["cellColor", "Cell Color"],
        ["fontColor", "Font Color"],
        ["icon", "Conditional Formatting Icon"]
      ],
      from?.on.value ?? "value"
    );
    on.setAttribute("aria-label", ctx.t("Sort On"));
    let order = select(ctx, [["asc", "A to Z"]], descending ? "desc" : "asc");
    order.setAttribute("aria-label", ctx.t("Order"));
    let choice = select(ctx, [], void 0, true);
    choice.setAttribute("aria-label", ctx.t("Color"));
    let listPick = select(
      ctx,
      [
        ...allLists().map((items2, i) => [String(i), items2.join(", ")]),
        [NEW_LIST, ctx.t("New list...")]
      ],
      void 0,
      true
    );
    listPick.setAttribute("aria-label", ctx.t("Custom List..."));
    let listText = textInput(ctx, "");
    listText.setAttribute("aria-label", ctx.t("List entries"));
    let caption = el(ctx, "span", "xve-field-label xve-sort-caption"), element = row(ctx, caption, column, on, choice, order, listPick, listText), level = { element, column, on, order, choice, listPick, listText };
    element.addEventListener("focusin", () => {
      selected2 = levels.indexOf(level), render();
    });
    for (let sel of [on, column, order, listPick])
      sel.addEventListener("change", () => refresh(level));
    levels.splice(at, 0, level), selected2 = at, refresh(level), from && (order.value = from.order.value, choice.value = from.choice.value, listPick.value = from.listPick.value, listText.value = from.listText.value, refresh(level)), render();
  }, rebuildColumns = () => {
    choicesCache.clear();
    let options2 = lineOptions();
    for (let level of levels) {
      let value = options2.some(([v]) => v === level.column.value) ? level.column.value : options2[0][0];
      fill(level.column, options2, true), level.column.value = value, level.column.setAttribute("aria-label", ctx.t(across() ? "Row" : "Column")), refresh(level);
    }
  };
  addLevel(
    t.active.col >= region.start.col && t.active.col <= region.end.col ? t.active.col : region.start.col,
    false
  ), header.input.addEventListener("change", rebuildColumns), orientation.addEventListener("change", () => {
    for (let level of levels) level.column.replaceChildren();
    rebuildColumns();
  });
  let add = button(ctx, "Add Level"), remove = button(ctx, "Delete Level"), copy = button(ctx, "Copy Level"), up = button(ctx, "Move Up"), down = button(ctx, "Move Down"), options = button(ctx, "Options...");
  options.addEventListener("click", () => optionsPanel.hidden = !optionsPanel.hidden), add.addEventListener("click", () => {
    let used = new Set(levels.map((l) => Number(l.column.value))), [from, to] = across() ? [region.start.row, region.end.row] : [region.start.col, region.end.col], at = from;
    for (; used.has(at) && at < to; ) at++;
    addLevel(at, false);
  }), remove.addEventListener("click", () => {
    levels.length <= 1 || (levels.splice(selected2, 1), selected2 = Math.max(0, Math.min(selected2, levels.length - 1)), render());
  }), copy.addEventListener("click", () => {
    let level = levels[selected2];
    level && addLevel(Number(level.column.value), level.order.value === "desc", selected2 + 1, level);
  });
  let move = (delta) => {
    let to = selected2 + delta;
    if (to < 0 || to >= levels.length) return;
    let [level] = levels.splice(selected2, 1);
    level && levels.splice(to, 0, level), selected2 = to, render();
  };
  up.addEventListener("click", () => move(-1)), down.addEventListener("click", () => move(1));
  let keyOf2 = (level) => {
    let col = Number(level.column.value), on = level.on.value;
    if (on === "value") {
      let spec2 = { col, descending: level.order.value === "desc" };
      if (level.order.value === "custom") {
        let items2 = level.listPick.value === NEW_LIST ? parseSortList(level.listText.value) : allLists()[Number(level.listPick.value)] ?? [];
        items2.length && (spec2.customList = items2);
      }
      return spec2;
    }
    let spec = { col, descending: level.order.value === "bottom" };
    if (on === "icon") {
      let [set, index] = level.choice.value.split(":");
      spec.sortOn = "icon", spec.icon = set && index !== void 0 ? { set, index: Number(index) } : { set: "" };
    } else
      spec.sortOn = on === "fontColor" ? "fontColor" : "cellColor", level.choice.value && (spec.color = level.choice.value);
    return spec;
  };
  return showDialog(ctx, {
    name: "sort",
    heading: "Sort",
    wide: true,
    body: [row(ctx, add, remove, copy, up, down, options, header.wrapper), optionsPanel, list],
    opened: () => levels[0]?.column.focus(),
    submit: () => {
      let keys = levels.map(keyOf2);
      for (let [i, level] of levels.entries())
        level.listPick.value === NEW_LIST && keys[i]?.customList && saveUserSortList(keys[i].customList);
      return t.session.sort(t.sheet, region, keys, header.input.checked, {
        ...across() ? { leftToRight: true } : {},
        ...caseBox.input.checked ? { caseSensitive: true } : {}
      }), keys;
    }
  });
}

// src/xlsx/dialogs/register-rules.ts
function registerRuleDialogs(ctx) {
  let d = ctx.dialogs;
  d.register("cf-quick", (c, props2) => cfQuickDialog(c, props2)), d.register("cf-rule", (c, props2) => cfRuleDialog(c, props2)), d.register("cf-manager", (c) => cfManagerDialog(c)), d.register("data-validation", (c) => dataValidationDialog(c)), d.register("sort", (c) => sortDialog(c)), d.register("hyperlink", (c) => hyperlinkDialog(c));
}
var MENTION_SEARCH_DELAY = 150;
function attachMentions(ctx, area, message, directory) {
  if (!directory) return { elements: [], added: () => {
  } };
  let doc = area.ownerDocument, accounts = /* @__PURE__ */ new Map(), tracked = [];
  if (message) {
    let added = message.mentions ?? [];
    tracked = commentMentionSpans(message).map((span, index) => {
      let id = `${span.origin}:${index}`;
      if (span.origin === "added") {
        let source = added.find((m) => m.start === span.start && m.length === span.length);
        accounts.set(id, {
          ...source?.userId ? { userId: source.userId } : {},
          ...source?.providerId ? { providerId: source.providerId } : {}
        });
      }
      return {
        start: span.start,
        length: span.length,
        id,
        name: span.name,
        origin: span.origin
      };
    });
  }
  let before = area.value, listId = nextId("mentions"), list = doc.createElement("div");
  list.className = "xve-mention-list", list.id = listId, list.setAttribute("role", "listbox"), list.setAttribute("aria-label", ctx.t("People to mention")), list.hidden = true;
  let status = doc.createElement("div");
  status.className = "xve-visually-hidden", status.setAttribute("role", "status"), area.setAttribute("aria-autocomplete", "list"), area.setAttribute("aria-haspopup", "listbox");
  let people = [], active2 = -1, seq = 0, abort, lastQuery, timer, composing = false, close = () => {
    seq += 1, clearTimeout(timer), timer = void 0, abort?.abort(), abort = void 0, lastQuery = void 0, people = [], active2 = -1, list.hidden = true, list.replaceChildren(), area.removeAttribute("aria-controls"), area.removeAttribute("aria-activedescendant");
  }, mark = () => {
    list.querySelectorAll('[role="option"]').forEach((option, index) => {
      option.setAttribute("aria-selected", String(index === active2));
    });
    let current = list.children[active2];
    current ? (area.setAttribute("aria-activedescendant", current.id), current.scrollIntoView?.({ block: "nearest" })) : area.removeAttribute("aria-activedescendant");
  }, pick = (person) => {
    let caret = area.selectionStart ?? area.value.length, id = `new:${person.id}`;
    accounts.set(id, {
      ...person.userId ? { userId: person.userId } : {},
      ...person.providerId ? { providerId: person.providerId } : {}
    });
    let result = insertMention(area.value, tracked, caret, { id, name: person.displayName });
    tracked = result.mentions.map(
      (m) => "origin" in m ? m : { ...m, origin: "new" }
    ), area.value = result.text, before = result.text, area.setSelectionRange(result.caret, result.caret), close(), area.focus();
  }, show = (found) => {
    people = found, list.replaceChildren(), found.forEach((person, index) => {
      let option = doc.createElement("div");
      option.id = `${listId}-${index}`, option.className = "xve-mention-option", option.setAttribute("role", "option"), option.setAttribute("aria-selected", "false");
      let name = doc.createElement("span");
      if (name.textContent = person.displayName, option.append(name), person.email) {
        let email = doc.createElement("span");
        email.className = "xve-mention-email", email.textContent = ` ${person.email}`, option.append(email);
      }
      option.addEventListener("mousedown", (event) => event.preventDefault()), option.addEventListener("click", (event) => {
        event.preventDefault(), event.stopPropagation(), pick(person);
      }), list.append(option);
    }), active2 = found.length ? 0 : -1, list.hidden = !found.length, found.length ? area.setAttribute("aria-controls", listId) : area.removeAttribute("aria-controls"), status.textContent = found.length ? ctx.t("People found: {count}. Use the up and down arrow keys to choose one.", {
      count: found.length
    }) : ctx.t("No people found."), mark();
  }, update2 = () => {
    let query = mentionQueryAt(area.value, area.selectionStart ?? area.value.length);
    if (!query) return close();
    if (query.query === lastQuery && !list.hidden) return;
    lastQuery = query.query, abort?.abort(), clearTimeout(timer);
    let mine = ++seq, controller = abort = new AbortController();
    timer = setTimeout(() => {
      search(query.query, mine, controller);
    }, MENTION_SEARCH_DELAY);
  }, search = (text3, mine, controller) => (async () => {
    try {
      let raw = await directory.search({
        query: text3,
        limit: PEOPLE_RESULT_LIMIT,
        signal: controller.signal
      });
      mine === seq && show(normalizePersonRecords(raw));
    } catch {
      mine === seq && show([]);
    }
  })();
  return area.addEventListener("input", () => {
    tracked = moveSpans(before, area.value, tracked), before = area.value, composing || update2();
  }), area.addEventListener("compositionstart", () => composing = true), area.addEventListener("compositionend", () => {
    composing = false, update2();
  }), area.addEventListener("click", update2), area.addEventListener("keyup", (event) => {
    ["ArrowLeft", "ArrowRight", "Home", "End", "PageUp", "PageDown"].includes(event.key) && update2();
  }), area.addEventListener("blur", close), area.addEventListener("keydown", (event) => {
    if (event.isComposing || event.keyCode === 229 || list.hidden) return;
    let count = people.length;
    if (event.key === "ArrowDown" || event.key === "ArrowUp") {
      if (!count) return;
      active2 = (active2 + (event.key === "ArrowDown" ? 1 : -1) + count) % count, mark();
    } else if ((event.key === "Enter" || event.key === "Tab") && people[active2])
      pick(people[active2]);
    else if (event.key === "Escape")
      close();
    else return;
    event.preventDefault(), event.stopPropagation();
  }), {
    elements: [list, status],
    added: () => tracked.filter((m) => m.origin !== "file").map((m) => ({
      start: m.start,
      length: m.length,
      name: m.name ?? "",
      ...accounts.get(m.id ?? "") ?? {}
    }))
  };
}

// src/xlsx/dialogs/comment-editor.ts
function openCommentEditor(ctx, mode = "comment") {
  let t = target(ctx);
  if (!t) return Promise.resolve(void 0);
  let note = mode === "note", at = t.active, existing = t.ws.comments.find((c) => c.address.row === at.row && c.address.col === at.col);
  if (note && existing?.replies) return Promise.resolve(void 0);
  let initialText = existing?.text, initialXml = existing?.threadedXml, initialResolved = existing?.resolved ?? false, root = textArea(ctx, initialText ?? "", 4), directory = note ? void 0 : customizationOf(ctx).people, replies = (existing?.replies ?? []).map((reply, index) => ({
    source: reply,
    text: reply.text,
    xml: reply.threadedXml,
    author: reply.author,
    index,
    input: textArea(ctx, reply.text)
  })), resolved = existing?.replies ? checkbox(ctx, "Resolved", existing.resolved ?? false) : void 0, rootMentions = attachMentions(ctx, root, existing, directory), replyMentions = replies.map(
    (reply) => attachMentions(ctx, reply.input, reply.source, directory)
  ), body = [
    field(ctx, note ? "Note" : "Comment", root),
    ...rootMentions.elements,
    ...replies.flatMap(({ input, author }, index) => [
      field(
        ctx,
        ctx.t("Reply {number} ({author})", {
          number: index + 1,
          author
        }),
        input
      ),
      ...replyMentions[index]?.elements ?? []
    ])
  ];
  return resolved && body.push(resolved.wrapper), showDialog(ctx, {
    name: mode,
    heading: note ? existing ? "Edit Note" : "New Note" : existing ? "Edit Comment" : "New Comment",
    body,
    opened: () => {
      root.focus(), root.select();
    },
    submit: () => {
      let rootChanged = !existing || root.value !== initialText, changed = replies.filter((reply) => reply.input.value !== reply.text), resolutionChanged = resolved && resolved.input.checked !== initialResolved;
      for (let input of [
        ...rootChanged ? [root] : [],
        ...changed.map((reply) => reply.input)
      ])
        if (!input.value.trim())
          return invalid(ctx, input, note ? "Type a note first." : "Type a comment first.");
      if (!rootChanged && !changed.length && !resolutionChanged) return root.value;
      let sheet = t.session.workbook.sheets.indexOf(t.ws), current = t.ws.comments.find(
        (c) => c.address.row === at.row && c.address.col === at.col
      );
      return ctx.session() !== t.session || sheet < 0 || !!existing != !!current || initialXml !== current?.threadedXml || rootChanged && current && current.text !== initialText && current.text !== root.value || changed.some((reply) => {
        let now = current?.replies?.[reply.index];
        return !now || (reply.xml !== void 0 ? reply.xml !== now.threadedXml : reply.source !== now) || now.text !== reply.text && now.text !== reply.input.value;
      }) ? invalid(ctx, root, "The comment changed. Reopen it and try again.") : (t.session.batch(
        note ? existing ? "Edit note" : "New note" : existing ? "Edit comment" : "New comment",
        () => {
          rootChanged && root.value !== current?.text && t.session.setComment(
            sheet,
            at,
            root.value,
            current?.author ?? ctx.authorName(),
            !note,
            rootMentions.added()
          ), changed.forEach(({ input, index }) => {
            t.session.setCommentReply(sheet, at, index, input.value, replyMentions[index]?.added());
          }), resolutionChanged && t.session.setCommentResolved(sheet, at, resolved.input.checked);
        }
      ), root.value);
    }
  });
}

// src/xlsx/dialogs/simple.ts
var columnWidth = (ctx) => {
  let t = target(ctx);
  if (!t) return DEFAULT_COL_WIDTH;
  let col = t.active.col;
  return t.ws.columns.find((c) => col >= c.min && col <= c.max)?.width ?? t.ws.defaultColWidth ?? DEFAULT_COL_WIDTH;
};
function registerSimpleDialogs(ctx) {
  let d = ctx.dialogs;
  d.register("confirm", (c, props2) => confirmDialog$1(c, props2)), d.register("rename-sheet", (c, props2) => {
    let session = c.session(), index = typeof props2 == "number" ? props2 : c.activeSheet(), ws = session?.workbook.sheets[index];
    return !session || !ws ? Promise.resolve(void 0) : textPrompt(c, {
      name: "rename-sheet",
      heading: "Rename Sheet",
      label: "Sheet name",
      value: ws.name,
      validate: (value) => {
        if (value !== ws.name)
          return validateSheetName(session.workbook, value, index) ?? void 0;
      },
      apply: (value) => {
        value !== ws.name && session.renameSheet(index, value);
      }
    });
  }), d.register("row-height", (c) => {
    let t = target(c);
    if (!t) return Promise.resolve(void 0);
    let current = t.ws.rowInfo.get(t.active.row)?.height ?? t.ws.defaultRowHeight;
    return numberPrompt(c, {
      name: "row-height",
      heading: "Row Height",
      label: "Row height:",
      value: current,
      min: 0,
      max: 409,
      step: 0.25,
      apply: (value) => t.session.setRowHeight(t.sheet, rowsOf(t.ranges), value)
    });
  }), d.register("column-width", (c) => {
    let t = target(c);
    return t ? numberPrompt(c, {
      name: "column-width",
      heading: "Column Width",
      label: "Column width:",
      value: Math.round(columnWidth(c) * 100) / 100,
      min: 0,
      max: 255,
      step: 0.01,
      apply: (value) => t.session.setColumnWidth(t.sheet, colsOf(t.ranges), value)
    }) : Promise.resolve(void 0);
  }), d.register("default-width", (c) => {
    let t = target(c);
    return t ? numberPrompt(c, {
      name: "default-width",
      heading: "Standard Width",
      label: "Standard column width:",
      value: t.ws.defaultColWidth ?? DEFAULT_COL_WIDTH,
      min: 0,
      max: 255,
      step: 0.01,
      apply: (value) => t.session.setDefaultColumnWidth(t.sheet, value)
    }) : Promise.resolve(void 0);
  }), d.register("table-name", (c) => {
    let t = target(c), table = activeTable(c);
    return !t || !table ? Promise.resolve(void 0) : textPrompt(c, {
      name: "table-name",
      heading: "Table Name",
      label: "Table Name:",
      value: table.displayName,
      validate: (value) => validateTableName(t.workbook, value, table),
      apply: (value) => t.session.updateTable(t.sheet, table.name, { name: value })
    });
  }), d.register("table-resize", (c) => {
    let t = target(c), table = activeTable(c);
    return !t || !table ? Promise.resolve(void 0) : textPrompt(c, {
      name: "table-resize",
      heading: "Resize Table",
      label: "Select the new data range for your table:",
      value: rangeShown(c, table.range),
      note: "The headers must remain in the same row, and the resulting table range must overlap the original table range.",
      validate: (value) => {
        let r = parseRange(referenceTyped(c, value).replace(/^.*!/, "").replace(/\$/g, ""));
        if (!r) return "The reference is not valid.";
        if (r.start.row !== table.range.start.row)
          return "The headers must remain in the same row.";
      },
      apply: (value) => {
        let r = parseRange(referenceTyped(c, value).replace(/^.*!/, "").replace(/\$/g, ""));
        r && t.session.resizeTable(t.sheet, table.name, r);
      }
    });
  }), d.register("chart-title", (c) => {
    let found = activeChart(c);
    return found ? textPrompt(c, {
      name: "chart-title",
      heading: "Chart Title",
      label: "Title:",
      value: found.chart.title ?? "",
      apply: (value) => editChart(c, () => ({ title: value.trim() || UNSET }))
    }) : Promise.resolve(void 0);
  }), d.register("comment", (ctx2) => openCommentEditor(ctx2)), d.register("note", (ctx2) => openCommentEditor(ctx2, "note")), d.register("unhide-sheet", (c) => {
    let session = c.session();
    if (!session) return Promise.resolve(void 0);
    let items2 = session.workbook.sheets.flatMap(
      (s, i) => s.state === "hidden" ? [[String(i), s.name]] : []
    );
    return pickDialog(c, {
      name: "unhide-sheet",
      heading: "Unhide",
      label: "Unhide sheet:",
      items: items2,
      apply: (value) => {
        session.setSheetState(Number(value), "visible"), c.setActiveSheet(Number(value));
      }
    });
  }), d.register("use-in-formula", (c) => {
    let t = target(c);
    if (!t) return Promise.resolve(void 0);
    let names = t.workbook.definedNames.filter(
      (n) => !n.hidden && !n.name.startsWith("_xlnm.") && (n.localSheet === void 0 || n.localSheet === t.sheet)
    );
    return pickDialog(c, {
      name: "use-in-formula",
      heading: "Paste Name",
      label: "Paste name",
      items: names.map((n) => [n.name, n.name]),
      apply: (name) => {
        let grid = c.grid(), cell = getCell(t.ws, t.active.row, t.active.col);
        grid ? grid.beginEdit(cell?.formula !== void 0 ? `=${cell.formula}${name}` : `=${name}`) : t.session.setCellInput(t.sheet, t.active.row, t.active.col, `=${name}`);
      }
    });
  });
}
function openCellShift(ctx, mode) {
  let t = target(ctx);
  if (!t) return Promise.resolve(void 0);
  let options = mode === "insert" ? [
    ["right", "Shift cells right"],
    ["down", "Shift cells down"],
    ["row", "Entire row"],
    ["column", "Entire column"]
  ] : [
    ["left", "Shift cells left"],
    ["up", "Shift cells up"],
    ["row", "Entire row"],
    ["column", "Entire column"]
  ], r = t.range, wide = r.end.col - r.start.col > r.end.row - r.start.row, choice = radios(ctx, mode === "insert" ? "Insert" : "Delete", options, mode === "insert" ? wide ? "down" : "right" : wide ? "up" : "left");
  return showDialog(ctx, {
    name: mode === "insert" ? "insert-cells" : "delete-cells",
    heading: mode === "insert" ? "Insert" : "Delete",
    body: choice.element,
    opened: () => choice.inputs.find((i) => i.checked)?.focus(),
    submit: async () => {
      let value = choice.get(), { session, sheet } = t;
      if ((value === "right" || value === "down" || value === "left" || value === "up") && bandShiftAllowed(t.ws, r, value) && bandShiftUnmerges(t.ws, r, value) && (await ctx.dialogs.open("confirm", {
        heading: mode === "insert" ? "Insert" : "Delete",
        message: "This operation will cause some merged cells to unmerge. Do you want to continue?"
      }) !== true || ctx.session() !== session || ctx.readOnly()))
        return;
      let rows = r.end.row - r.start.row + 1, cols = r.end.col - r.start.col + 1;
      return value === "row" ? mode === "insert" ? session.insertRows(sheet, r.start.row, rows) : session.deleteRows(sheet, r.start.row, rows) : value === "column" ? mode === "insert" ? session.insertColumns(sheet, r.start.col, cols) : session.deleteColumns(sheet, r.start.col, cols) : value === "right" || value === "down" ? session.insertCellsShift(sheet, r, value) : (value === "left" || value === "up") && session.deleteCellsShift(sheet, r, value), value;
    }
  });
}
function openOutlineAxis(ctx, mode) {
  let heading2 = mode === "group" ? "Group" : "Ungroup", choice = radios(
    ctx,
    heading2,
    [
      ["rows", "Rows"],
      ["cols", "Columns"]
    ],
    "rows"
  );
  return showDialog(ctx, {
    name: mode,
    heading: heading2,
    body: choice.element,
    opened: () => choice.inputs.find((i) => i.checked)?.focus(),
    submit: () => choice.get() === "cols" ? "cols" : "rows"
  });
}
var cleanRef = (value) => value.trim().replace(/^=/, "").replace(/^.*!/, "").replace(/\$/g, "");
function openCreateTable(ctx, props2 = {}) {
  let t = target(ctx);
  if (!t) return Promise.resolve(void 0);
  let region = regionOf(t), absolute2 = formatRange(region).replace(/([A-Z]+)(\d+)/g, "$$$1$$$2"), ref = textInput(ctx, `=${referenceShown(ctx, absolute2)}`), headers = checkbox(ctx, "My table has headers", guessHeader(t.ws, region));
  return showDialog(ctx, {
    name: "create-table",
    heading: "Create Table",
    body: [field(ctx, "Where is the data for your table?", ref), headers.wrapper],
    opened: () => {
      ref.focus(), ref.select();
    },
    submit: () => {
      let range2 = parseRange(cleanRef(referenceTyped(ctx, ref.value)));
      if (!range2) {
        ctx.toast(ctx.t("The reference is not valid."), "warning"), ref.focus();
        return;
      }
      try {
        return t.session.createTable(t.sheet, range2, headers.input.checked, props2.styleName);
      } catch (error) {
        ctx.toast(ctx.t(error instanceof Error ? error.message : String(error)), "error");
        return;
      }
    }
  });
}
function dateInputToSerial(value, date1904) {
  let match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(value);
  if (!match) return;
  let ms = Date.UTC(Number(match[1]), Number(match[2]) - 1, Number(match[3]));
  return Number.isNaN(ms) ? void 0 : Math.floor(dateToSerial(new Date(ms), date1904));
}
function serialToDateInput(serial2, date1904 = false) {
  let n = Number(serial2);
  return serial2.trim() === "" || !Number.isFinite(n) ? "" : serialToDate(n, date1904).toISOString().slice(0, 10);
}

// src/xlsx/dialogs/custom-autofilter.ts
var OPERATORS2 = [
  ["equals", "equals"],
  ["notEquals", "does not equal"],
  ["greaterThan", "is greater than"],
  ["greaterThanOrEqual", "is greater than or equal to"],
  ["lessThan", "is less than"],
  ["lessThanOrEqual", "is less than or equal to"],
  ["beginsWith", "begins with"],
  ["notBeginsWith", "does not begin with"],
  ["endsWith", "ends with"],
  ["notEndsWith", "does not end with"],
  ["contains", "contains"],
  ["notContains", "does not contain"]
], DATE_OPERATORS = /* @__PURE__ */ new Set([
  "equals",
  "notEquals",
  "greaterThan",
  "greaterThanOrEqual",
  "lessThan",
  "lessThanOrEqual"
]);
function openCustomAutoFilter(ctx, props2) {
  let t = target(ctx), filter = t?.ws.autoFilter;
  if (!t || !filter) return Promise.resolve(void 0);
  let col = props2.col ?? t.active.col, offset = col - filter.range.start.col, column = filter.columns?.find((c) => c.offset === offset), kind = props2.kind ?? "text", head = displayText(t.workbook, getCell(t.ws, filter.range.start.row, col)), rows = (column?.custom?.conditions ?? []).map(decodeCondition), first = rows[0] ?? {
    op: props2.between ? "greaterThanOrEqual" : props2.operator ?? "equals",
    value: ""
  }, second = props2.between ? { op: "lessThanOrEqual", value: "" } : rows[1], date = kind === "date", operators = date ? OPERATORS2.filter(([op2]) => DATE_OPERATORS.has(op2)) : OPERATORS2, build = (initial) => {
    let op2 = select(ctx, operators, initial?.op ?? "equals");
    op2.setAttribute("aria-label", ctx.t("Operator"));
    let value = el(ctx, "input", "xve-input");
    return value.type = date ? "date" : "text", value.setAttribute("aria-label", ctx.t("Value")), value.value = initial ? date ? serialToDateInput(initial.value) : initial.value : "", { op: op2, value };
  }, a = build(first), b = build(second), join = radios(
    ctx,
    "Combine with",
    [
      ["and", "And"],
      ["or", "Or"]
    ],
    props2.between || column?.custom?.and ? "and" : "or"
  ), wrap = (parts) => {
    let row2 = el(ctx, "div", "xve-row");
    return row2.append(parts.op, parts.value), row2;
  }, hint = date ? text(ctx, "Pick a date for each comparison.") : text(
    ctx,
    "Use ? to represent any single character and * to represent any series of characters."
  );
  return showDialog(ctx, {
    name: "custom-autofilter",
    heading: "Custom AutoFilter",
    body: [
      text(ctx, "Show rows where: {name}", "xve-note", { name: head }),
      field(ctx, "First condition", wrap(a)),
      join.element,
      field(ctx, "Second condition", wrap(b)),
      hint
    ],
    opened: () => a.value.focus(),
    submit: () => {
      let entries = [];
      for (let part of [a, b])
        if (!(!part.value.value.trim() && part === b))
          if (date) {
            let serial2 = dateInputToSerial(part.value.value, t.workbook.date1904);
            if (serial2 === void 0) {
              ctx.toast(ctx.t("Pick a date for each comparison."), "warning");
              return;
            }
            entries.push({ op: part.op.value, value: String(serial2) });
          } else entries.push({ op: part.op.value, value: part.value.value });
      return t.session.setFilterCriteria(t.sheet, col, customFilter(entries, join.get() === "and")), true;
    }
  });
}
function openTop10Filter(ctx, props2) {
  let t = target(ctx), filter = t?.ws.autoFilter;
  if (!t || !filter) return Promise.resolve(void 0);
  let col = props2.col ?? t.active.col, current = filter.columns?.find((c) => c.offset === col - filter.range.start.col)?.top10, side = select(
    ctx,
    [
      ["top", "Top"],
      ["bottom", "Bottom"]
    ],
    current && !current.top ? "bottom" : "top"
  );
  side.setAttribute("aria-label", ctx.t("Top or bottom"));
  let count = numberInput(ctx, current?.value ?? 10, 1, 500);
  count.setAttribute("aria-label", ctx.t("Number of items"));
  let unit = select(
    ctx,
    [
      ["items", "Items"],
      ["percent", "Percent"]
    ],
    current?.percent ? "percent" : "items"
  );
  return unit.setAttribute("aria-label", ctx.t("Items or percent")), showDialog(ctx, {
    name: "top10-filter",
    heading: "Top 10 AutoFilter",
    body: [field(ctx, "Show", row(ctx, side, count, unit))],
    opened: () => count.focus(),
    submit: () => {
      let value = Number(count.value);
      if (!Number.isFinite(value) || value < 1 || value > 500) {
        ctx.toast(ctx.t("Enter a number from 1 to 500."), "warning");
        return;
      }
      return t.session.setFilterCriteria(
        t.sheet,
        col,
        topFilterCriteria(side.value === "top", unit.value === "percent", Math.floor(value))
      ), true;
    }
  });
}
function seriesValues(start, count, type, step2, options = {}) {
  let out = [start], value = start;
  for (let i = 1; i < count; i++) {
    type === "linear" ? value = start + step2 * i : type === "growth" ? value = value * step2 : value = nextDate(value, step2, options.unit ?? "day", options.date1904 ?? false);
    let stop = options.stop;
    if (stop !== void 0 && (step2 >= 0 || type === "growth" ? value > stop : value < stop)) break;
    out.push(Math.round(value * 1e10) / 1e10);
  }
  return out;
}
function nextDate(serial2, step2, unit, date1904) {
  if (unit === "day") return serial2 + step2;
  if (unit === "weekday") {
    let s = serial2, left = Math.abs(step2), dir = step2 >= 0 ? 1 : -1;
    for (; left > 0; ) {
      s += dir;
      let day = serialToDate(s, date1904).getUTCDay();
      day !== 0 && day !== 6 && left--;
    }
    return s;
  }
  let d = serialToDate(serial2, date1904), months = unit === "month" ? step2 : step2 * 12, next = new Date(
    Date.UTC(
      d.getUTCFullYear(),
      d.getUTCMonth() + months,
      d.getUTCDate(),
      d.getUTCHours(),
      d.getUTCMinutes(),
      d.getUTCSeconds()
    )
  );
  return dateToSerial(next, date1904);
}
function openFillSeries(ctx) {
  let t = target(ctx);
  if (!t) return Promise.resolve(void 0);
  let r = t.range, inRows = r.end.col - r.start.col >= r.end.row - r.start.row, startCell = getCell(t.ws, r.start.row, r.start.col), isDate = typeof startCell?.value == "number" && /[dmy]/i.test(styleAt(t.workbook, startCell.styleId).numFmt.replace(/"[^"]*"/g, "")), direction = radios(
    ctx,
    "Series in",
    [
      ["rows", "Rows"],
      ["columns", "Columns"]
    ],
    inRows ? "rows" : "columns"
  ), type = radios(
    ctx,
    "Type",
    [
      ["linear", "Linear"],
      ["growth", "Growth"],
      ["date", "Date"]
    ],
    isDate ? "date" : "linear"
  ), unit = radios(
    ctx,
    "Date unit",
    [
      ["day", "Day"],
      ["weekday", "Weekday"],
      ["month", "Month"],
      ["year", "Year"]
    ],
    "day"
  ), trend = checkbox(ctx, "Trend"), step2 = textInput(ctx, "1"), stop = textInput(ctx, ""), syncInputs = () => {
    let date = type.get() === "date";
    for (let input of unit.inputs) input.disabled = !date;
    trend.input.disabled = date, date && (trend.input.checked = false), step2.disabled = stop.disabled = trend.input.checked;
  };
  for (let input of type.inputs) input.addEventListener("change", syncInputs);
  return trend.input.addEventListener("change", syncInputs), syncInputs(), showDialog(ctx, {
    name: "fill-series",
    heading: "Series",
    body: [
      row(ctx, direction.element, type.element, unit.element),
      trend.wrapper,
      row(ctx, field(ctx, "Step value:", step2), field(ctx, "Stop value:", stop))
    ],
    opened: () => step2.focus(),
    submit: () => {
      let kind = type.get(), fit = trend.input.checked && kind !== "date", stepValue = Number(step2.value.trim()), stopValue = stop.value.trim() ? Number(stop.value.trim()) : void 0;
      if (!fit && (!step2.value.trim() || !Number.isFinite(stepValue) || stopValue !== void 0 && !Number.isFinite(stopValue))) {
        ctx.toast(ctx.t("Enter a number."), "warning"), step2.focus();
        return;
      }
      let rows = direction.get() === "rows", lanes = rows ? r.end.row - r.start.row + 1 : r.end.col - r.start.col + 1, length = rows ? r.end.col - r.start.col + 1 : r.end.row - r.start.row + 1;
      if (fit && length * lanes > 2e4) {
        ctx.toast(ctx.t("Select a smaller range for the trend."), "warning");
        return;
      }
      let written = 0;
      if (t.session.batch("Series", () => {
        for (let lane = 0; lane < lanes; lane++) {
          let row0 = rows ? r.start.row + lane : r.start.row, col0 = rows ? r.start.col : r.start.col + lane, first = getCell(t.ws, row0, col0);
          if (typeof first?.value != "number") continue;
          let values;
          if (fit) {
            let cells = Array.from(
              { length },
              (_, k) => getCell(t.ws, rows ? row0 : row0 + k, rows ? col0 + k : col0)
            );
            if (cells.some(
              (cell) => cell?.formula !== void 0 || cell?.value != null && typeof cell.value != "number"
            ))
              continue;
            values = fitFillTrend(
              cells.map((cell) => typeof cell?.value == "number" ? cell.value : null),
              kind
            );
          } else
            values = seriesValues(first.value, length, kind, stepValue, {
              ...stopValue !== void 0 ? { stop: stopValue } : {},
              unit: unit.get(),
              date1904: t.workbook.date1904
            });
          if (!values) continue;
          let grid = rows ? [values] : values.map((v) => [v]);
          t.session.setRangeValues(t.sheet, { row: row0, col: col0 }, grid);
          let numFmt = styleAt(t.workbook, first.styleId).numFmt, end = rows ? { row: row0, col: col0 + values.length - 1 } : { row: row0 + values.length - 1, col: col0 };
          numFmt !== "General" && t.session.applyStyle(t.sheet, [{ start: { row: row0, col: col0 }, end }], { numFmt }), written += values.length;
        }
      }), fit && written === 0) {
        ctx.toast(ctx.t("Start the trend with two numbers (positive for growth)."), "warning");
        return;
      }
      return written;
    }
  });
}

// src/xlsx/dialogs/move-copy-sheet.ts
var END = "end";
function moveTarget(from, before) {
  return before > from ? before - 1 : before;
}
function openMoveCopySheet(ctx) {
  let session = ctx.session();
  if (!session) return Promise.resolve(void 0);
  if (session.workbook.structureLocked)
    return ctx.toast(ctx.t("Workbook structure is protected."), "warning"), Promise.resolve(void 0);
  let from = ctx.activeSheet(), book = select(ctx, [["this", "(current workbook)"]], "this");
  book.disabled = true;
  let list = listBox(ctx, "Before sheet:");
  list.setItems([
    ...session.workbook.sheets.map((s, i) => [String(i), s.name]),
    [END, ctx.t("(move to end)")]
  ]), list.select(String(Math.min(from + 1, session.workbook.sheets.length - 1)));
  let copy = checkbox(ctx, "Create a copy");
  return showDialog(ctx, {
    name: "move-copy-sheet",
    heading: "Move or Copy",
    body: [
      text(ctx, "Move selected sheets", "xve-field-label"),
      field(ctx, "To book:", book),
      text(ctx, "Before sheet:", "xve-field-label"),
      list.element,
      copy.wrapper
    ],
    opened: () => list.element.focus(),
    submit: () => {
      let choice = list.value();
      if (choice === void 0) return;
      let count = session.workbook.sheets.length, before = choice === END ? count : Number(choice), result = from;
      return session.batch(copy.input.checked ? "Copy sheet" : "Move sheet", () => {
        if (copy.input.checked) {
          let dup = session.duplicateSheet(from), beforeNow = before > from ? before + 1 : before, to = Math.min(moveTarget(dup, beforeNow), session.workbook.sheets.length - 1);
          to !== dup && session.moveSheet(dup, to), result = to;
        } else {
          let to = Math.min(moveTarget(from, before), count - 1);
          to !== from && session.moveSheet(from, to), result = to;
        }
      }), ctx.setActiveSheet(result), result;
    }
  });
}

// src/xlsx/dialogs/page-header.ts
function headerTab(ctx, setup) {
  let changes = /* @__PURE__ */ new Map(), fields = [
    ["header", "Header:"],
    ["footer", "Footer:"],
    ["firstHeader", "First Page Header:"],
    ["firstFooter", "First Page Footer:"],
    ["evenHeader", "Even Page Header:"],
    ["evenFooter", "Even Page Footer:"]
  ], active2, inputs = fields.map(([key, label]) => {
    let original = setup[key] ?? "", shown3 = original.startsWith("&C") && !/&[LR]/.test(original.slice(2)) ? original.slice(2) : original, input = textArea(ctx, shown3, 2), read = () => input.value ? /&[LCR]/.test(input.value) ? input.value : `&C${input.value}` : void 0;
    return input.addEventListener("input", () => changes.set(key, read)), input.addEventListener("change", () => changes.set(key, read)), input.addEventListener("focus", () => {
      active2 = input;
    }), { key, input, field: field(ctx, label, input) };
  });
  active2 = inputs[0].input;
  let checks = [
    ["differentFirst", "Different first page", false],
    ["differentOddEven", "Different odd and even pages", false],
    ["scaleWithDoc", "Scale header and footer with document", true],
    ["alignWithMargins", "Align header and footer with margins", true]
  ].map(([key, label, fallback]) => {
    let check = checkbox(ctx, label, setup[key] ?? fallback);
    return check.input.addEventListener("change", () => {
      changes.set(key, () => check.input.checked), update2();
    }), { key, ...check };
  }), update2 = () => {
    for (let input of inputs)
      (input.key.startsWith("first") || input.key.startsWith("even")) && (input.input.disabled = !checks.find(
        (check) => check.key === (input.key.startsWith("first") ? "differentFirst" : "differentOddEven")
      ).input.checked);
  };
  update2();
  let insert = select(
    ctx,
    [
      ["", "Insert Field"],
      ["&P", "Page Number"],
      ["&N", "Total Pages"],
      ["&A", "Sheet Name"],
      ["&F", "File Name"],
      ["&D", "Date"],
      ["&T", "Time"]
    ],
    ""
  ), insertCode = (control, wrap = false) => {
    if (!control.value || active2.disabled) return;
    let start = active2.selectionStart, selected2 = wrap ? active2.value.slice(start, active2.selectionEnd) : "";
    active2.setRangeText(
      control.value + selected2 + (selected2 ? control.value : ""),
      start,
      active2.selectionEnd,
      "end"
    ), active2.dispatchEvent(new ctx.host.ownerDocument.defaultView.Event("input", { bubbles: true })), control.value = "", active2.focus();
  };
  insert.addEventListener("change", () => insertCode(insert));
  let formatting = select(
    ctx,
    [
      ["", "Insert Formatting"],
      ["&B", "Bold"],
      ["&I", "Italic"],
      ["&U", "Underline"],
      ["&S", "Strikethrough"]
    ],
    ""
  );
  return formatting.addEventListener("change", () => insertCode(formatting, true)), {
    panel: panel(
      ctx,
      row(ctx, field(ctx, "Insert Field", insert)),
      row(ctx, field(ctx, "Insert Formatting", formatting)),
      text(
        ctx,
        'Formatting: &B bold, &I italic, &U underline, &S strike, &18 font size, &KFF0000 RGB color, &"Arial,Regular" font.'
      ),
      ...checks.map((check) => check.wrapper),
      text(
        ctx,
        "Use &L, &C and &R for sections. Fields: &P page, &N total pages, &A sheet, &F file, &D date, &T time. Use && for an ampersand. Unsupported formatting codes are preserved."
      ),
      ...inputs.map((input) => input.field)
    ),
    read: () => Object.fromEntries([...changes].map(([key, read]) => [key, read()]))
  };
}

// src/xlsx/dialogs/page-setup-tabs.ts
var DEFAULT_MARGINS = {
  top: 0.75,
  bottom: 0.75,
  left: 0.7,
  right: 0.7,
  header: 0.3,
  footer: 0.3
};
function pageTab(ctx, setup) {
  let firstNumber = numberInput(ctx, setup.firstPageNumber ?? 1, 0, 32767), useFirstNumber = checkbox(
    ctx,
    "Use first page number",
    setup.firstPageNumber !== void 0
  ), orientation = radios(
    ctx,
    "Orientation",
    [
      ["portrait", "Portrait"],
      ["landscape", "Landscape"]
    ],
    setup.orientation ?? "portrait"
  ), fit = setup.fitToWidth !== void 0 || setup.fitToHeight !== void 0, scaling = radios(
    ctx,
    "Scaling",
    [
      ["adjust", "Adjust to (% normal size)"],
      ["fit", "Fit to pages"]
    ],
    fit ? "fit" : "adjust"
  ), scale = numberInput(ctx, setup.scale ?? 100, 10, 400), wide = numberInput(ctx, setup.fitToWidth ?? 1, 0, 32767), tall = numberInput(ctx, setup.fitToHeight ?? 1, 0, 32767), paper = select(
    ctx,
    PAPER_SIZES.map(([code, label]) => [String(code), label]),
    String(setup.paperSize ?? 1)
  );
  return {
    panel: panel(
      ctx,
      orientation.element,
      scaling.element,
      row(
        ctx,
        field(ctx, "Scale %", scale),
        field(ctx, "Pages wide", wide),
        field(ctx, "Pages tall", tall)
      ),
      field(ctx, "Paper size", paper),
      useFirstNumber.wrapper,
      field(ctx, "First page number", firstNumber)
    ),
    read() {
      let out = {
        firstPageNumber: useFirstNumber.input.checked ? Number(firstNumber.value) : void 0,
        orientation: orientation.get(),
        paperSize: Number(paper.value)
      };
      if (useFirstNumber.input.checked && (!Number.isInteger(out.firstPageNumber) || out.firstPageNumber < 0 || out.firstPageNumber > 32767))
        return "Enter a first page number between 0 and 32767.";
      if (scaling.get() === "fit") {
        let w = Number(wide.value), h2 = Number(tall.value);
        if (!Number.isInteger(w) || !Number.isInteger(h2) || w < 0 || h2 < 0)
          return "Enter a whole number of pages.";
        out.fitToWidth = w, out.fitToHeight = h2, out.scale = void 0;
      } else {
        let s = Number(scale.value);
        if (!Number.isFinite(s) || s < 10 || s > 400) return "Enter a scale between 10 and 400.";
        out.scale = Math.round(s), out.fitToWidth = void 0, out.fitToHeight = void 0;
      }
      return out;
    }
  };
}
function marginsTab(ctx, setup, ws) {
  let m = setup.margins ?? DEFAULT_MARGINS, inputs = [
    ["top", "Top"],
    ["bottom", "Bottom"],
    ["left", "Left"],
    ["right", "Right"],
    ["header", "Header"],
    ["footer", "Footer"]
  ].map(
    ([key, label]) => [key, label, numberInput(ctx, m[key], 0, 49, 0.05)]
  ), horizontal = checkbox(ctx, "Horizontally", !!ws.printOptions?.horizontalCentered), vertical = checkbox(ctx, "Vertically", !!ws.printOptions?.verticalCentered);
  return {
    panel: panel(
      ctx,
      fieldset(
        ctx,
        "Margins (inches)",
        ...inputs.map(([, label, input]) => field(ctx, label, input))
      ),
      fieldset(ctx, "Center on page", horizontal.wrapper, vertical.wrapper)
    ),
    centered: () => ({
      horizontalCentered: horizontal.input.checked,
      verticalCentered: vertical.input.checked
    }),
    read() {
      let margins = { ...DEFAULT_MARGINS };
      for (let [key, , input] of inputs) {
        let v = Number(input.value);
        if (!Number.isFinite(v) || v < 0 || v > 49)
          return "Margins must be between 0 and 49 inches.";
        margins[key] = v;
      }
      return { margins };
    }
  };
}
function sheetTab(ctx, setup, ws) {
  let existingTitles = printTitles(ctx.workbook(), ctx.activeSheet()), repeatRows = textInput(
    ctx,
    existingTitles.rows ? referenceShown(ctx, formatPrintTitleSpan(existingTitles.rows, "row")) : ""
  ), repeatColumns = textInput(
    ctx,
    existingTitles.columns ? referenceShown(ctx, formatPrintTitleSpan(existingTitles.columns, "col")) : ""
  ), titlesChanged = false;
  for (let input of [repeatRows, repeatColumns])
    input.addEventListener("input", () => {
      titlesChanged = true;
    }), input.addEventListener("change", () => {
      titlesChanged = true;
    });
  let order = select(
    ctx,
    [
      ["downThenOver", "Down, then over"],
      ["overThenDown", "Over, then down"]
    ],
    setup.pageOrder ?? "downThenOver"
  ), areaText = setup.printArea ? formatRange(setup.printArea) : "", area = textInput(
    ctx,
    usesR1C1(ctx) ? referenceShown(ctx, areaText.replace(/([A-Z]+)(\d+)/g, "$$$1$$$2")) : areaText
  ), gridlines = checkbox(ctx, "Gridlines", !!ws.printOptions?.gridLines), headings = checkbox(ctx, "Row and column headings", !!ws.printOptions?.headings);
  return {
    panel: panel(
      ctx,
      field(ctx, "Print area", area),
      field(ctx, "Rows to repeat at top", repeatRows),
      field(ctx, "Columns to repeat at left", repeatColumns),
      ...existingTitles.unsupported ? [
        text(
          ctx,
          "Existing print titles are unsupported. Changing a title range replaces them; leaving the fields unchanged preserves them."
        )
      ] : [],
      field(ctx, "Page order", order),
      fieldset(ctx, "Print", gridlines.wrapper, headings.wrapper)
    ),
    gridlines: () => gridlines.input.checked,
    titles: () => {
      if (titlesChanged)
        try {
          return {
            rows: parsePrintTitleSpan(referenceTyped(ctx, repeatRows.value), "row"),
            columns: parsePrintTitleSpan(referenceTyped(ctx, repeatColumns.value), "col")
          };
        } catch {
          return "Print titles must be whole rows or whole columns.";
        }
    },
    headings: () => headings.input.checked,
    read() {
      let value = referenceTyped(ctx, area.value).replace(/^.*!/, "").replace(/\$/g, "");
      if (!value)
        return {
          printArea: void 0,
          pageOrder: order.value
        };
      let range2 = parseRange(value);
      return range2 ? { printArea: range2, pageOrder: order.value } : "The reference is not valid.";
    }
  };
}

// src/xlsx/dialogs/page-setup.ts
function openPageSetup(ctx, props2 = {}) {
  let t = target(ctx);
  if (!t) return Promise.resolve(void 0);
  let setup = t.ws.pageSetup ?? {}, page = pageTab(ctx, setup), margins = marginsTab(ctx, setup, t.ws), header = headerTab(ctx, setup), sheet = sheetTab(ctx, setup, t.ws), view = tabs(
    ctx,
    [
      { id: "page", label: "Page", panel: page.panel },
      { id: "margins", label: "Margins", panel: margins.panel },
      { id: "header", label: "Header/Footer", panel: header.panel },
      { id: "sheet", label: "Sheet", panel: sheet.panel }
    ],
    props2.tab ?? "page"
  );
  return showDialog(ctx, {
    name: "page-setup",
    heading: "Page Setup",
    wide: true,
    body: view.element,
    opened: () => view.element.querySelector('[role="tab"][aria-selected="true"]')?.focus(),
    submit: () => {
      let patch = {};
      for (let [id, tab] of [
        ["page", page],
        ["margins", margins],
        ["header", header],
        ["sheet", sheet]
      ]) {
        let result = tab.read();
        if (typeof result == "string") {
          view.show(id), ctx.toast(ctx.t(result), "warning");
          return;
        }
        Object.assign(patch, result);
      }
      let titles = sheet.titles();
      if (typeof titles == "string") {
        view.show("sheet"), ctx.toast(ctx.t(titles), "warning");
        return;
      }
      return t.session.batch("Page Setup", () => {
        titles && t.session.setPrintTitles(t.sheet, titles), t.session.setPageSetup(t.sheet, patch);
        let named = t.workbook.definedNames.some(
          (n) => n.name === "_xlnm.Print_Area" && n.localSheet === t.sheet
        );
        !patch.printArea && named && t.session.deleteDefinedName("_xlnm.Print_Area", t.sheet);
        let options = {
          gridLines: sheet.gridlines(),
          headings: sheet.headings(),
          ...margins.centered()
        }, current = t.ws.printOptions ?? {};
        Object.keys(options).some((key) => !!current[key] !== options[key]) && t.session.setPrintOptions(t.sheet, options);
      }), patch;
    }
  });
}

// src/xlsx/dialogs/paste-special.ts
var PASTE = [
  ["all", "All"],
  ["formulas", "Formulas"],
  ["values", "Values"],
  ["formats", "Formats"],
  ["noBorders", "All except borders"],
  ["mergeFormats", "All merging conditional formats"],
  ["widths", "Column widths"],
  ["comments", "Comments"],
  ["validation", "Validation"]
], OPERATIONS = [
  ["none", "None"],
  ["add", "Add"],
  ["subtract", "Subtract"],
  ["multiply", "Multiply"],
  ["divide", "Divide"]
];
function openPasteSpecial(ctx) {
  let paste = radios(ctx, "Paste", PASTE, "all"), operation = radios(ctx, "Operation", OPERATIONS, "none"), skip = checkbox(ctx, "Skip blanks"), transpose = checkbox(ctx, "Transpose");
  return showDialog(ctx, {
    name: "paste-special",
    heading: "Paste Special",
    body: [row(ctx, paste.element, operation.element), row(ctx, skip.wrapper, transpose.wrapper)],
    opened: () => paste.inputs[0]?.focus(),
    submit: () => ({
      mode: paste.get(),
      transpose: transpose.input.checked,
      skipBlanks: skip.input.checked,
      operation: operation.get()
    })
  });
}
var PROTECT_ACTIONS = [
  ["selectLockedCells", "Select locked cells", true],
  ["selectUnlockedCells", "Select unlocked cells", true],
  ["formatCells", "Format cells", false],
  ["formatColumns", "Format columns", false],
  ["formatRows", "Format rows", false],
  ["insertColumns", "Insert columns", false],
  ["insertRows", "Insert rows", false],
  ["insertHyperlinks", "Insert hyperlinks", false],
  ["deleteColumns", "Delete columns", false],
  ["deleteRows", "Delete rows", false],
  ["sort", "Sort", false],
  ["autoFilter", "Use AutoFilter", false],
  ["objects", "Edit objects", false]
], passwordInput = (ctx) => {
  let input = textInput(ctx);
  return input.type = "password", input.autocomplete = "new-password", input;
};
function passwordPair(ctx, label) {
  let first = passwordInput(ctx), again = passwordInput(ctx);
  return {
    fields: [field(ctx, label, first), field(ctx, "Reenter password to proceed:", again)],
    read: () => {
      if (first.value !== again.value) {
        invalid(ctx, again, "Confirmation password is not identical.");
        return;
      }
      return first.value;
    }
  };
}
function openProtectSheet(ctx) {
  let t = target(ctx);
  if (!t) return Promise.resolve(void 0);
  let protect = checkbox(ctx, "Protect worksheet and contents of locked cells", true), password = passwordPair(ctx, "Password to unprotect sheet:"), allowed = t.ws.protection?.allow, checks = PROTECT_ACTIONS.map(
    ([allow, label, on]) => [allow, checkbox(ctx, label, allowed ? allowed.includes(allow) : on)]
  );
  return showDialog(ctx, {
    name: "protect-sheet",
    heading: "Protect Sheet",
    body: [
      protect.wrapper,
      ...password.fields,
      fieldset(ctx, "Allow all users of this worksheet to:", ...checks.map(([, c]) => c.wrapper))
    ],
    opened: () => protect.input.focus(),
    submit: () => {
      if (!protect.input.checked) {
        ctx.toast(ctx.t("Select Protect worksheet and contents of locked cells first."), "warning");
        return;
      }
      let secret = password.read();
      if (secret === void 0) return;
      let protection = {
        sheet: true,
        allow: checks.filter(([, c]) => c.input.checked).map(([allow]) => allow)
      };
      return t.session.setSheetProtection(t.sheet, protection, secret), protection;
    }
  });
}
function askPassword(ctx, name, heading2, check) {
  let input = passwordInput(ctx);
  return showDialog(ctx, {
    name,
    heading: heading2,
    body: [field(ctx, "Password:", input)],
    opened: () => input.focus(),
    submit: () => check(input.value) ? input.value : invalid(ctx, input, "The password you supplied is not correct.")
  });
}
async function unprotectSheet(ctx) {
  let t = target(ctx);
  if (!t?.ws.protection?.sheet) return false;
  if (!t.ws.protection.passwordHash && !t.ws.protection.modernHash)
    return t.session.setSheetProtection(t.sheet, void 0), true;
  let password = await askPassword(
    ctx,
    "unprotect-sheet",
    "Unprotect Sheet",
    (value) => verifySheetPassword(t.ws, value)
  );
  return password === void 0 ? false : (t.session.setSheetProtection(t.sheet, void 0, password), true);
}
async function toggleWorkbookProtection(ctx) {
  let session = ctx.session();
  if (!session) return false;
  let workbook = session.workbook;
  if (workbook.structureLocked) {
    if (!workbook.workbookPasswordHash && !workbook.workbookModernHash)
      return session.setWorkbookProtection(false), true;
    let password2 = await askPassword(
      ctx,
      "unprotect-workbook",
      "Unprotect Workbook",
      (value) => verifyWorkbookPassword(workbook, value)
    );
    return password2 === void 0 ? false : (session.setWorkbookProtection(false, password2), true);
  }
  let password = passwordPair(ctx, "Password (optional):"), structure = checkbox(ctx, "Structure", true);
  return structure.input.disabled = true, await showDialog(ctx, {
    name: "protect-workbook",
    heading: "Protect Structure and Windows",
    body: [fieldset(ctx, "Protect workbook for", structure.wrapper), ...password.fields],
    submit: () => {
      let secret = password.read();
      if (secret !== void 0)
        return session.setWorkbookProtection(true, secret), true;
    }
  }) === true;
}
function openRemoveDuplicates(ctx) {
  let t = target(ctx);
  if (!t) return Promise.resolve(void 0);
  let region = regionOf(t), headers = checkbox(ctx, "My data has headers", guessHeader(t.ws, region)), list = el(ctx, "div"), cols = [], labels = () => {
    list.replaceChildren(), cols.length = 0;
    for (let col = region.start.col; col <= region.end.col; col++) {
      let head = getCell(t.ws, region.start.row, col)?.value, name = headers.input.checked && head !== null && head !== void 0 && head !== "" ? String(typeof head == "object" ? head.error : head) : ctx.t("Column {name}", { name: columnLabel(col) }), box = el(ctx, "label", "xve-check"), input = el(ctx, "input");
      input.type = "checkbox", input.checked = true, input.setAttribute("aria-label", name);
      let span = el(ctx, "span");
      span.textContent = name, box.append(input, span), list.append(box), cols.push({ col, input, wrapper: box });
    }
  };
  labels(), headers.input.addEventListener("change", labels);
  let all = button(ctx, "Select All"), none = button(ctx, "Unselect All");
  return all.addEventListener("click", () => cols.forEach((c) => c.input.checked = true)), none.addEventListener("click", () => cols.forEach((c) => c.input.checked = false)), showDialog(ctx, {
    name: "remove-duplicates",
    heading: "Remove Duplicates",
    body: [row(ctx, all, none), headers.wrapper, fieldset(ctx, "Columns", list)],
    opened: () => all.focus(),
    submit: () => {
      let chosen = cols.filter((c) => c.input.checked).map((c) => c.col);
      if (!chosen.length) {
        ctx.toast(ctx.t("Select at least one column."), "warning");
        return;
      }
      let hasHeader = headers.input.checked, { removed, remaining } = t.session.removeDuplicates(t.sheet, region, chosen, hasHeader);
      return ctx.toast(
        ctx.t("{removed} duplicate values found and removed; {kept} unique values remain.", {
          removed,
          kept: remaining
        }),
        "info"
      ), removed;
    }
  });
}
function openAdvancedFilter(ctx) {
  let t = target(ctx);
  if (!t) return Promise.resolve(void 0);
  let region = regionOf(t), action = radios(
    ctx,
    "Action",
    [
      ["filter-in-place", "Filter the list, in-place"],
      ["copy-to-location", "Copy to another location"]
    ],
    "filter-in-place"
  ), listRange = textInput(ctx, rangeShown(ctx, region)), criteriaRange = textInput(ctx), copyTo = textInput(ctx), uniqueOnly = checkbox(ctx, "Unique records only", false), syncCopyTo = () => {
    copyTo.disabled = action.get() !== "copy-to-location";
  };
  for (let input of action.inputs) input.addEventListener("change", syncCopyTo);
  return syncCopyTo(), showDialog(ctx, {
    name: "advanced-filter",
    heading: "Advanced Filter",
    body: [
      action.element,
      field(ctx, "List range:", listRange),
      field(ctx, "Criteria range:", criteriaRange),
      field(ctx, "Copy to:", copyTo),
      uniqueOnly.wrapper
    ],
    opened: () => listRange.focus(),
    submit: () => {
      let list = resolveReference(ctx, listRange.value, 0, r1c1Base(ctx));
      if (!list) return invalid(ctx, listRange, "The reference is not valid.");
      let rawCriteria = criteriaRange.value.trim(), criteria = rawCriteria ? resolveReference(ctx, rawCriteria, 0, r1c1Base(ctx)) : void 0;
      if (rawCriteria && !criteria)
        return invalid(ctx, criteriaRange, "The reference is not valid.");
      let mode = action.get(), copy = mode === "copy-to-location" ? resolveReference(ctx, copyTo.value, 0, r1c1Base(ctx)) : void 0;
      if (mode === "copy-to-location" && !copy)
        return invalid(ctx, copyTo, "The reference is not valid.");
      let options = {
        listRange: list.range,
        action: mode,
        uniqueOnly: uniqueOnly.input.checked,
        ...criteria ? { criteriaRange: criteria.range, criteriaSheet: criteria.sheet } : {},
        ...copy ? { copyTo: copy.range, copyToSheet: copy.sheet } : {}
      };
      return t.session.applyAdvancedFilter(list.sheet, options);
    }
  });
}
var SUBTOTAL_FUNCTION_OPTIONS = [
  ["sum", "Sum"],
  ["counta", "Count"],
  ["average", "Average"],
  ["max", "Max"],
  ["min", "Min"],
  ["product", "Product"],
  ["count", "Count Numbers"],
  ["stdev", "StdDev"],
  ["stdevp", "StdDevp"],
  ["var", "Var"],
  ["varp", "Varp"]
];
async function openSubtotal(ctx) {
  let t = target(ctx);
  if (!t) return;
  let region = regionOf(t), hasHeader = guessHeader(t.ws, region), columns = [];
  for (let col = region.start.col; col <= region.end.col; col++) {
    let head = getCell(t.ws, region.start.row, col)?.value, label = hasHeader && head !== null && head !== void 0 && head !== "" ? String(typeof head == "object" ? head.error : head) : ctx.t("Column {name}", { name: columnLabel(col) });
    columns.push({ col, label });
  }
  let groupBy = select(
    ctx,
    columns.map((c) => [String(c.col), c.label]),
    String(region.start.col),
    true
  ), fn = select(ctx, SUBTOTAL_FUNCTION_OPTIONS, "sum"), list = el(ctx, "div"), checks = [];
  for (let { col, label } of columns) {
    let box = el(ctx, "label", "xve-check"), input = el(ctx, "input");
    input.type = "checkbox", input.checked = col === region.end.col, input.setAttribute("aria-label", label);
    let span = el(ctx, "span");
    span.textContent = label, box.append(input, span), list.append(box), checks.push({ col, input });
  }
  let replace = checkbox(ctx, "Replace current subtotals", true), pageBreak = checkbox(ctx, "Page break between groups", false), summaryBelow = checkbox(ctx, "Summary below data", true), removeAll = button(ctx, "Remove All"), removed;
  return await showDialog(
    ctx,
    {
      name: "subtotal",
      heading: "Subtotal",
      body: [
        field(ctx, "At each change in:", groupBy),
        field(ctx, "Use function:", fn),
        fieldset(ctx, "Add subtotal to:", list),
        replace.wrapper,
        pageBreak.wrapper,
        summaryBelow.wrapper
      ],
      buttons: [removeAll],
      opened: () => groupBy.focus(),
      submit: () => {
        let chosen = checks.filter((c) => c.input.checked).map((c) => c.col);
        if (!chosen.length) {
          ctx.toast(ctx.t("Select at least one column."), "warning");
          return;
        }
        return t.session.applySubtotal(t.sheet, region, {
          atEachChangeIn: Number(groupBy.value),
          fn: fn.value,
          addSubtotalTo: chosen,
          replaceExisting: replace.input.checked,
          pageBreakBetweenGroups: pageBreak.input.checked,
          summaryBelowData: summaryBelow.input.checked,
          hasHeader
        });
      }
    },
    (open) => {
      removeAll.addEventListener("click", () => {
        removed = t.session.removeSubtotals(t.sheet, region, hasHeader), open.close();
      });
    }
  ) ?? removed;
}

// src/xlsx/dialogs/consolidate.ts
function formatSourceKey(ctx, sheetName, range2) {
  return `${/^[A-Za-z_][A-Za-z0-9_.]*$/.test(sheetName) ? sheetName : `'${sheetName.replace(/'/g, "''")}'`}!${rangeShown(ctx, range2)}`;
}
function openConsolidate(ctx) {
  let t = target(ctx);
  if (!t) return Promise.resolve(void 0);
  let fn = select(ctx, SUBTOTAL_FUNCTION_OPTIONS, "sum"), reference = textInput(ctx), addBtn = button(ctx, "Add"), delBtn = button(ctx, "Delete"), sources = [], list = listBox(ctx, "All references:"), topRow = checkbox(ctx, "Top row", false), leftCol = checkbox(ctx, "Left column", false), syncList = () => {
    list.setItems(sources.map((s) => [s.key, s.key])), delBtn.disabled = sources.length === 0;
  }, addRef = (raw) => {
    let resolved = resolveReference(ctx, raw, 0, r1c1Base(ctx));
    if (!resolved) return false;
    let sheetName = t.workbook.sheets[resolved.sheet]?.name ?? `Sheet${resolved.sheet + 1}`, key = formatSourceKey(ctx, sheetName, resolved.range);
    return sources.some((s) => s.key === key) || (sources.push({ key, source: { sheet: resolved.sheet, range: resolved.range } }), syncList()), list.select(key), reference.value = "", true;
  };
  return addBtn.addEventListener("click", () => {
    addRef(reference.value) || invalid(ctx, reference, "The reference is not valid.");
  }), delBtn.addEventListener("click", () => {
    let selected2 = list.value();
    if (!selected2) return;
    let idx = sources.findIndex((s) => s.key === selected2);
    idx >= 0 && (sources.splice(idx, 1), syncList());
  }), syncList(), showDialog(ctx, {
    name: "consolidate",
    heading: "Consolidate",
    body: [
      field(ctx, "Function:", fn),
      row(ctx, field(ctx, "Reference:", reference), addBtn),
      text(ctx, "All references:", "xve-field-label"),
      row(ctx, list.element, delBtn),
      fieldset(ctx, "Use labels in", topRow.wrapper, leftCol.wrapper)
    ],
    opened: () => reference.focus(),
    submit: () => reference.value.trim() && !addRef(reference.value) ? invalid(ctx, reference, "The reference is not valid.") : sources.length ? t.session.consolidate(
      t.sheet,
      t.active,
      sources.map((s) => s.source),
      {
        fn: fn.value,
        useTopRow: topRow.input.checked,
        useLeftColumn: leftCol.input.checked
      }
    ) : invalid(ctx, reference, "Add at least one reference to consolidate.")
  });
}
var range = (from, to, skip = []) => {
  let out = [];
  for (let c = from; c <= to; c++) skip.includes(c) || out.push(String.fromCodePoint(c));
  return out;
}, SYMBOL_SUBSETS = [
  ["latin1", "Latin-1 Supplement", range(161, 255, [173])],
  [
    "punctuation",
    "General Punctuation",
    [
      "\u2010",
      "\u2013",
      "\u2018",
      "\u2019",
      "\u201A",
      "\u201C",
      "\u201D",
      "\u201E",
      "\u2020",
      "\u2021",
      "\u2022",
      "\u2026",
      "\u2030",
      "\u2032",
      "\u2033",
      "\u2039",
      "\u203A",
      "\u203C",
      "\u2044"
    ]
  ],
  [
    "currency",
    "Currency Symbols",
    ["$", "\xA2", "\xA3", "\xA5", "\u20AC", "\u20A3", "\u20A4", "\u20A6", "\u20A9", "\u20AA", "\u20AB", "\u20AD", "\u20B1", "\u20B9", "\u20BA", "\u20BD", "\u20BF"]
  ],
  [
    "math",
    "Mathematical Operators",
    [
      "\xB1",
      "\xD7",
      "\xF7",
      "\u2200",
      "\u2202",
      "\u2203",
      "\u2205",
      "\u2207",
      "\u2208",
      "\u2209",
      "\u220F",
      "\u2211",
      "\u2212",
      "\u221A",
      "\u221E",
      "\u2220",
      "\u2227",
      "\u2228",
      "\u2229",
      "\u222A",
      "\u222B",
      "\u2248",
      "\u2260",
      "\u2261",
      "\u2264",
      "\u2265",
      "\u2282",
      "\u2283",
      "\u2286",
      "\u2287",
      "\u2295",
      "\u22A5",
      "\xB0",
      "\u2030",
      "\u2032"
    ]
  ],
  ["arrows", "Arrows", range(8592, 8613).concat(["\u21B5", "\u21D0", "\u21D1", "\u21D2", "\u21D3", "\u21D4"])],
  ["greek", "Greek and Coptic", range(913, 937, [930]).concat(range(945, 969))],
  [
    "box",
    "Box Drawing",
    [
      "\u2500",
      "\u2502",
      "\u250C",
      "\u2510",
      "\u2514",
      "\u2518",
      "\u251C",
      "\u2524",
      "\u252C",
      "\u2534",
      "\u253C",
      "\u2550",
      "\u2551",
      "\u2554",
      "\u2557",
      "\u255A",
      "\u255D",
      "\u2560",
      "\u2563",
      "\u2566",
      "\u2569",
      "\u256C",
      "\u2580",
      "\u2584",
      "\u2588",
      "\u2591",
      "\u2592",
      "\u2593",
      "\u25A0",
      "\u25A1",
      "\u25B2",
      "\u25BA",
      "\u25BC",
      "\u25C4",
      "\u25CB",
      "\u25CF",
      "\u2605",
      "\u2606",
      "\u2713",
      "\u2717"
    ]
  ]
], recent = [
  "\u20AC",
  "\xA3",
  "\xA5",
  "\xA9",
  "\xAE",
  "\u2122",
  "\xB1",
  "\u2260",
  "\u2264",
  "\u2265",
  "\xF7",
  "\xD7",
  "\u221E",
  "\xB5",
  "\u03B1",
  "\u03B2"
], codeOf = (ch) => `U+${(ch.codePointAt(0) ?? 0).toString(16).toUpperCase().padStart(4, "0")}`;
function cellEditSelection(ctx) {
  let field2 = ctx.root.activeElement;
  if (!(!ctx.grid()?.isEditing() || !(field2 instanceof HTMLTextAreaElement)))
    return { field: field2, start: field2.selectionStart, end: field2.selectionEnd, text: field2.value };
}
function insertSymbol(ctx, symbol, caret = cellEditSelection(ctx)) {
  let t = target(ctx);
  if (!t) return;
  let grid = ctx.grid();
  if (caret && grid?.isEditing() && caret.field.isConnected && caret.field.value === caret.text)
    caret.field.setRangeText(symbol, caret.start, caret.end, "end"), caret.field.dispatchEvent(new Event("input", { bubbles: true }));
  else {
    if (grid?.isEditing())
      return;
    {
      let cell = getCell(t.ws, t.active.row, t.active.col), current = cell?.formula !== void 0 ? `=${cell.formula}` : cell?.value === null || cell?.value === void 0 ? "" : typeof cell.value == "object" ? cell.value.error : String(cell.value);
      grid ? grid.beginEdit(current + symbol) : t.session.setCellInput(t.sheet, t.active.row, t.active.col, current + symbol);
    }
  }
  let i = recent.indexOf(symbol);
  i >= 0 && recent.splice(i, 1), recent.unshift(symbol), recent.length = Math.min(recent.length, 16);
}
function openSymbol(ctx) {
  let caret = cellEditSelection(ctx), before = target(ctx), subset = select(
    ctx,
    SYMBOL_SUBSETS.map(([id, label]) => [id, label]),
    "latin1"
  );
  for (let font of OFFICE_SYMBOL_FONTS) {
    let option = subset.ownerDocument.createElement("option");
    option.value = font, option.textContent = font, subset.append(option);
  }
  let grid = el(ctx, "div", "xve-symbols");
  grid.setAttribute("role", "grid"), grid.setAttribute("aria-label", ctx.t("Symbols"));
  let recentRow = el(ctx, "div", "xve-symbols");
  recentRow.setAttribute("aria-label", ctx.t("Recently used symbols:"));
  let code = textInput(ctx);
  code.spellcheck = false, code.maxLength = 8, code.placeholder = "00A9";
  let chosen = "", confirm = () => {
  }, choose = (ch, b) => {
    chosen = ch, code.value = codeOf(ch), code.removeAttribute("aria-invalid");
    for (let other of [...grid.children, ...recentRow.children])
      other.setAttribute("aria-pressed", String(other === b));
  }, cellButton = (ch) => {
    let b = el(ctx, "button", "xve-btn");
    return b.type = "button", b.textContent = ch, b.setAttribute("aria-label", codeOf(ch)), b.addEventListener("click", () => choose(ch, b)), b.addEventListener("dblclick", () => {
      choose(ch, b), confirm();
    }), b;
  }, fill = () => {
    let chars = SYMBOL_SUBSETS.find(([id]) => id === subset.value)?.[2] ?? officeSymbolFontGlyphs(subset.value);
    grid.replaceChildren(...chars.map(cellButton));
    let first = grid.firstElementChild;
    first && choose(first.textContent ?? "", first);
  };
  return subset.addEventListener("change", fill), code.addEventListener("input", () => {
    chosen = parseOfficeSymbolCode(code.value) ?? "", code.setAttribute("aria-invalid", String(!chosen));
    for (let option of [...grid.children, ...recentRow.children])
      option.setAttribute("aria-pressed", "false");
  }), code.addEventListener("keydown", (event) => {
    event.key === "Enter" && !event.isComposing && (event.preventDefault(), confirm());
  }), recentRow.replaceChildren(...recent.map(cellButton)), fill(), grid.addEventListener("keydown", (event) => {
    let list = [...grid.querySelectorAll("button")], i = list.indexOf(event.target), cols = 16, delta = { ArrowRight: 1, ArrowLeft: -1, ArrowDown: cols, ArrowUp: -cols }[event.key];
    if (event.key === "Enter" && i >= 0) {
      event.preventDefault(), choose(list[i]?.textContent ?? "", list[i]), confirm();
      return;
    }
    if (i < 0 || delta === void 0) return;
    event.preventDefault();
    let next = list[Math.max(0, Math.min(list.length - 1, i + delta))];
    next?.focus(), next && choose(next.textContent ?? "", next);
  }), showDialog(
    ctx,
    {
      name: "symbol",
      heading: "Symbol",
      wide: true,
      okLabel: "Insert",
      body: [
        field(ctx, "Subset:", subset),
        grid,
        text(ctx, "Recently used symbols:", "xve-field-label"),
        recentRow,
        field(ctx, "Character code", code)
      ],
      opened: () => grid.firstElementChild?.focus(),
      submit: () => {
        if (!chosen) return;
        let live = target(ctx);
        return live && before && live.session === before.session && live.sheet === before.sheet && live.active.row === before.active.row && live.active.col === before.active.col && insertSymbol(ctx, chosen, caret), chosen;
      }
    },
    (open) => {
      confirm = () => open.element.querySelector(".xve-btn-primary")?.click();
    }
  );
}
var cellText = (value) => value == null ? "" : String(typeof value == "object" ? value.error : value);
function openTextToColumns(ctx) {
  let t = target(ctx);
  if (!t) return Promise.resolve(void 0);
  let r = t.range, col = r.start.col, lines = [];
  for (let rowIndex = r.start.row; rowIndex <= r.end.row; rowIndex++)
    lines.push(cellText(getCell(t.ws, rowIndex, col)?.value));
  let kind = radios(
    ctx,
    "Original data type",
    [
      ["delimited", "Delimited"],
      ["fixed", "Fixed width"]
    ],
    "delimited"
  ), tab = checkbox(ctx, "Tab", true), semicolon = checkbox(ctx, "Semicolon"), comma = checkbox(ctx, "Comma"), space = checkbox(ctx, "Space"), other = checkbox(ctx, "Other:"), otherChar = textInput(ctx);
  otherChar.maxLength = 1, otherChar.setAttribute("aria-label", ctx.t("Other delimiter"));
  let consecutive = checkbox(ctx, "Treat consecutive delimiters as one"), qualifier = select(
    ctx,
    [
      ['"', '"'],
      ["'", "'"],
      ["", ctx.t("(none)")]
    ],
    '"',
    true
  ), breaks = textInput(ctx);
  breaks.placeholder = "5, 12";
  let destination = textInput(ctx, referenceListShown(ctx, [formatAddress(r.start)], "")), preview = el(ctx, "div", "xve-results");
  preview.setAttribute("aria-label", ctx.t("Data preview"));
  let options = () => ({
    delimiters: [
      ...tab.input.checked ? ["	"] : [],
      ...semicolon.input.checked ? [";"] : [],
      ...comma.input.checked ? [","] : [],
      ...space.input.checked ? [" "] : [],
      ...other.input.checked && otherChar.value ? [otherChar.value] : []
    ],
    consecutive: consecutive.input.checked,
    qualifier: qualifier.value
  }), splitter = () => {
    if (kind.get() === "fixed") {
      let positions = parseBreakPositions(breaks.value);
      return positions ? (line) => splitFixedWidth(line, positions) : void 0;
    }
    let opts = options();
    return (line) => splitDelimited(line, opts);
  }, refresh = () => {
    let split2 = splitter();
    breaks.setAttribute("aria-invalid", split2 ? "false" : "true");
    let table = el(ctx, "table");
    if (split2)
      for (let line of lines.slice(0, 5)) {
        let tr = el(ctx, "tr");
        for (let part of split2(line)) {
          let td = el(ctx, "td");
          td.textContent = part, tr.append(td);
        }
        table.append(tr);
      }
    preview.replaceChildren(table);
  }, delimitedPart = el(ctx, "div");
  delimitedPart.append(
    fieldset(
      ctx,
      "Delimiters",
      row(ctx, tab.wrapper, semicolon.wrapper, comma.wrapper, space.wrapper),
      row(ctx, other.wrapper, otherChar)
    ),
    consecutive.wrapper,
    field(ctx, "Text qualifier:", qualifier)
  );
  let fixedPart = el(ctx, "div");
  fixedPart.append(
    field(ctx, "Break positions:", breaks),
    text(ctx, "Each number ends a column after that character, for example 5, 12.")
  ), fixedPart.hidden = true;
  let showKind = () => {
    let fixed2 = kind.get() === "fixed";
    delimitedPart.hidden = fixed2, fixedPart.hidden = !fixed2, refresh();
  };
  kind.inputs.forEach((input) => input.addEventListener("change", showKind));
  for (let control of [
    tab.input,
    semicolon.input,
    comma.input,
    space.input,
    other.input,
    consecutive.input,
    qualifier
  ])
    control.addEventListener("change", refresh);
  return otherChar.addEventListener("input", () => {
    otherChar.value && (other.input.checked = true), refresh();
  }), breaks.addEventListener("input", refresh), refresh(), showDialog(ctx, {
    name: "text-to-columns",
    heading: "Convert Text to Columns",
    wide: true,
    body: [
      kind.element,
      delimitedPart,
      fixedPart,
      field(ctx, "Destination:", destination),
      preview
    ],
    opened: () => kind.inputs[0]?.focus(),
    submit: () => {
      let dest = parseAddress(
        referenceTyped(ctx, destination.value).replace(/^.*!/, "").replaceAll("$", "")
      );
      if (!dest) {
        ctx.toast(ctx.t("The reference is not valid."), "warning"), destination.focus();
        return;
      }
      let split2 = splitter();
      if (!split2)
        return invalid(
          ctx,
          breaks,
          "Enter break positions as whole numbers from 1, separated by commas."
        );
      let written = 0;
      return t.session.batch("Text to Columns", () => {
        lines.forEach((line, i) => {
          line && split2(line).forEach((part, j) => {
            t.session.setCellInput(t.sheet, dest.row + i, dest.col + j, part), written++;
          });
        });
      }), written;
    }
  });
}
var currentZoom = (ctx) => ctx.grid()?.zoom() ?? target(ctx)?.ws.view.zoom ?? 100;
function setZoom(ctx, percent) {
  let value = Math.max(10, Math.min(400, Math.round(percent))), grid = ctx.grid();
  if (grid) grid.setZoom(value);
  else {
    let t = target(ctx);
    t && t.session.setViewState(t.sheet, { zoom: value });
  }
  ctx.requestRender();
}
function zoomToFit(ctx) {
  let t = target(ctx);
  if (!t) return;
  let pane = ctx.root.querySelector?.('[part="grid"]'), width = pane?.clientWidth || 800, height = pane?.clientHeight || 500, metrics = createGridMetrics(t.ws, { zoom: 100 }), r = t.range, w = metrics.colLeft(r.end.col) + metrics.colWidth(r.end.col) - metrics.colLeft(r.start.col), h2 = metrics.rowTop(r.end.row) + metrics.rowHeight(r.end.row) - metrics.rowTop(r.start.row), fit = Math.min((width - 40) / Math.max(1, w), (height - 24) / Math.max(1, h2));
  return Math.max(10, Math.min(400, Math.floor(fit * 100)));
}
var frozen = (ctx) => !!target(ctx)?.ws.view.freeze;
function freeze(ctx, rows, cols) {
  let t = target(ctx);
  t && t.session.setFreeze(t.sheet, rows || cols ? { rows, cols } : void 0);
}
var split = (ctx) => !!target(ctx)?.ws.view.split;
function toggleSplit(ctx) {
  let t = target(ctx);
  if (!t) return;
  if (split(ctx)) return t.session.setSplit(t.sheet, void 0);
  let next = ctx.grid()?.splitAt?.(t.active);
  next && t.session.setSplit(t.sheet, next.split, next.topLeft);
}
var formulaBarHost = (ctx) => "showFormulaBar" in ctx.host ? ctx.host : void 0, viewMode = (ctx) => target(ctx)?.ws.view?.mode;
function setViewMode(ctx, mode) {
  let t = target(ctx);
  !t || t.ws.view?.mode === mode || (t.session.setViewState(t.sheet, { mode }), ctx.requestRender());
}
function workbookViewCommands() {
  let entry = (id, label, glyph, mode) => viewing({
    id,
    label,
    icon: icon(glyph),
    checked: (ctx) => viewMode(ctx) === mode,
    run: (ctx) => setViewMode(ctx, mode)
  });
  return [
    entry("view.normal", "Normal", "normalView", void 0),
    entry("view.page-break-preview", "Page Break Preview", "pageBreakView", "pageBreakPreview"),
    entry("view.page-layout", "Page Layout", "pageLayoutView", "pageLayout"),
    {
      id: "view.sheet-view",
      label: "Sheet View",
      icon: icon("customViews"),
      enabled: (ctx) => !!ctx.session() && !ctx.readOnly() && !ctx.collaborationActive?.() && !target(ctx)?.ws.protection,
      run: (ctx) => {
        ctx.dialogs.open("sheet-view");
      }
    },
    {
      id: "view.custom-views",
      label: "Custom Views",
      icon: icon("customViews"),
      enabled: (ctx) => !!ctx.session() && !ctx.readOnly(),
      run: (ctx) => {
        ctx.dialogs.open("custom-views");
      }
    }
  ];
}
function viewCommands() {
  return [
    ...workbookViewCommands(),
    {
      id: "view.formula-bar",
      label: "Formula Bar",
      icon: icon("formulaBar"),
      enabled: (ctx) => !!formulaBarHost(ctx),
      checked: (ctx) => formulaBarHost(ctx)?.showFormulaBar !== false,
      run: (ctx) => {
        let host = formulaBarHost(ctx);
        host && (host.showFormulaBar = !host.showFormulaBar);
      }
    },
    viewing({
      id: "view.zoom",
      label: "Zoom",
      icon: icon("zoom"),
      run: (ctx) => {
        ctx.dialogs.open("zoom");
      }
    }),
    viewing({
      id: "view.zoom-100",
      label: "100%",
      icon: icon("zoom100"),
      checked: (ctx) => currentZoom(ctx) === 100,
      run: (ctx) => setZoom(ctx, 100)
    }),
    viewing({
      id: "view.zoom-selection",
      label: "Zoom to Selection",
      icon: icon("zoomSelection"),
      run: (ctx) => {
        let zoom = zoomToFit(ctx), t = target(ctx);
        zoom === void 0 || !t || (setZoom(ctx, zoom), ctx.grid()?.scrollTo(t.range.start));
      }
    }),
    viewing({
      id: "view.split",
      label: "Split",
      icon: icon("split"),
      checked: split,
      run: toggleSplit
    }),
    viewing({
      id: "view.freeze-panes",
      label: "Freeze Panes",
      icon: icon("freeze"),
      checked: frozen,
      run: (ctx) => {
        let t = target(ctx);
        if (t) {
          if (frozen(ctx)) return freeze(ctx, 0, 0);
          freeze(ctx, t.active.row, t.active.col);
        }
      }
    }),
    viewing({
      id: "view.freeze-top-row",
      label: "Freeze Top Row",
      icon: icon("freeze"),
      run: (ctx) => freeze(ctx, 1, 0)
    }),
    viewing({
      id: "view.freeze-first-column",
      label: "Freeze First Column",
      icon: icon("freeze"),
      run: (ctx) => freeze(ctx, 0, 1)
    }),
    viewing({
      id: "view.unfreeze",
      label: "Unfreeze Panes",
      icon: icon("freeze"),
      enabled: frozen,
      run: (ctx) => freeze(ctx, 0, 0)
    }),
    {
      id: "help.shortcuts",
      label: "Keyboard Shortcuts",
      icon: icon("keyboard"),
      shortcut: "Ctrl+/",
      run: async (ctx) => {
        for (let id of [
          "shell.shortcut-help",
          "keyboard.shortcut-help",
          "help.keyboard-shortcuts"
        ])
          if (ctx.commands.get(id)) return void await ctx.commands.run(id);
        ctx.dialogs.open("shortcut-help");
      }
    },
    ...["help", "training", "feedback"].map((key) => ({
      id: `help.${key}`,
      label: key === "help" ? "Help" : key === "training" ? "Training" : "Feedback",
      icon: icon(key === "help" ? "helpCircle" : key),
      run: (ctx) => followHelpLink(ctx.host.ownerDocument, customizationOf(ctx).help[key])
    })),
    {
      id: "help.feature-status",
      label: "About and Feature Status",
      icon: icon("info"),
      run: (ctx) => {
        ctx.dialogs.open("feature-status");
      }
    }
  ];
}

// src/xlsx/dialogs/zoom.ts
var CHOICES = [
  ["200", "200%"],
  ["100", "100%"],
  ["75", "75%"],
  ["50", "50%"],
  ["25", "25%"],
  ["fit", "Fit selection"],
  ["custom", "Custom:"]
];
function openZoom(ctx) {
  let zoom = currentZoom(ctx), preset = CHOICES.find(([v]) => v === String(zoom))?.[0] ?? "custom", choice = radios(ctx, "Magnification", CHOICES, preset), custom = numberInput(ctx, zoom, 10, 400);
  return custom.addEventListener("input", () => choice.set("custom")), showDialog(ctx, {
    name: "zoom",
    heading: "Zoom",
    body: [choice.element, field(ctx, "Percent", custom)],
    opened: () => (choice.inputs.find((i) => i.checked) ?? custom).focus(),
    submit: () => {
      let value = choice.get(), percent;
      if (value === "fit") percent = zoomToFit(ctx);
      else if (value === "custom") {
        let n = Number(custom.value);
        if (!custom.value.trim() || !Number.isFinite(n) || n < 10 || n > 400) {
          ctx.toast(
            ctx.t("Enter a number between {min} and {max}.", { min: 10, max: 400 }),
            "warning"
          ), custom.focus();
          return;
        }
        percent = Math.round(n);
      } else percent = Number(value);
      if (percent !== void 0)
        return setZoom(ctx, percent), percent;
    }
  });
}
var toNumber = (input) => {
  let trimmed = input.trim().replace(/^=/, "");
  return trimmed === "" ? Number.NaN : Number(trimmed);
};
async function openGoalSeek(ctx) {
  let t = target(ctx);
  if (!t) return;
  let setCell = textInput(ctx, referenceListShown(ctx, [formatAddress(t.active)], "")), goal = textInput(ctx), changing = textInput(ctx), outcome = await showDialog(ctx, {
    name: "goal-seek",
    heading: "Goal Seek",
    body: [
      field(ctx, "Set cell:", setCell),
      field(ctx, "To value:", goal),
      field(ctx, "By changing cell:", changing)
    ],
    opened: () => goal.focus(),
    submit: () => {
      let typed = (text3) => usesR1C1(ctx) ? referenceTyped(ctx, text3) : text3, set = parseInputCell(t.ws, typed(setCell.value));
      if (!set) {
        ctx.toast(ctx.t("Reference is not valid."), "warning"), setCell.focus();
        return;
      }
      let by = parseInputCell(t.ws, typed(changing.value));
      if (!by) {
        ctx.toast(ctx.t("Reference is not valid."), "warning"), changing.focus();
        return;
      }
      let request2 = {
        sheet: t.sheet,
        target: set,
        goal: toNumber(goal.value),
        changing: by
      };
      return { request: request2, result: t.session.goalSeek(request2) };
    }
  });
  if (!outcome) return;
  let { request, result } = outcome, cell = formatAddress(request.target), current = displayText(t.workbook, getCell(t.ws, request.target.row, request.target.col)), keep = await showDialog(ctx, {
    name: "goal-seek-status",
    heading: "Goal Seek Status",
    body: [
      text(
        ctx,
        result.found ? "Goal Seeking with Cell {cell} found a solution." : "Goal Seeking with Cell {cell} may not have found a solution.",
        "xve-note",
        { cell }
      ),
      text(ctx, "Target value: {value}", "xve-note", { value: String(request.goal) }),
      text(ctx, "Current value: {value}", "xve-note", { value: current })
    ],
    submit: () => true
  });
  return keep || t.session.undo(), !!keep;
}
function openDataTable(ctx) {
  let t = target(ctx);
  if (!t) return Promise.resolve(void 0);
  let rowInput = textInput(ctx), colInput = textInput(ctx);
  return showDialog(ctx, {
    name: "data-table",
    heading: "Data Table",
    body: [
      field(ctx, "Row input cell:", rowInput),
      field(ctx, "Column input cell:", colInput),
      text(ctx, "Select the input values and formulas first, then name the input cells.")
    ],
    opened: () => rowInput.focus(),
    submit: () => {
      let typed = (text3) => usesR1C1(ctx) ? referenceTyped(ctx, text3) : text3;
      return t.session.createDataTable(t.sheet, {
        range: t.range,
        ...rowInput.value.trim() ? { rowInput: typed(rowInput.value) } : {},
        ...colInput.value.trim() ? { colInput: typed(colInput.value) } : {}
      }), true;
    }
  });
}
function readRange(text3) {
  let ref = text3.trim().replace(/^=/, "").replace(/^.*!/, "").replace(/\$/g, ""), range2 = ref ? parseRange(ref) : void 0;
  return range2 ? normalizeRange(range2) : void 0;
}
var addressOf = (r) => {
  let a = (row2, col) => {
    let letters = "";
    for (let n = col + 1; n > 0; n = Math.floor((n - 1) / 26))
      letters = String.fromCharCode(65 + (n - 1) % 26) + letters;
    return `$${letters}$${row2 + 1}`;
  }, start = a(r.start.row, r.start.col), end = a(r.end.row, r.end.col);
  return start === end ? start : `${start}:${end}`;
};
function suggestedRanges(range2) {
  if (!(range2.end.col <= range2.start.col))
    return {
      timeline: { start: range2.start, end: { row: range2.end.row, col: range2.start.col } },
      values: {
        start: { row: range2.start.row, col: range2.start.col + 1 },
        end: { row: range2.end.row, col: range2.start.col + 1 }
      }
    };
}
function parseEnd(text3, date1904) {
  let trimmed = text3.trim();
  if (trimmed === "") return Number.NaN;
  let number = Number(trimmed);
  if (Number.isFinite(number)) return number;
  let parsed = Date.parse(/^\d{4}-\d{2}-\d{2}$/.test(trimmed) ? `${trimmed}T00:00:00Z` : trimmed);
  return Number.isNaN(parsed) ? Number.NaN : Math.floor(dateToSerial(new Date(parsed), date1904));
}
function openForecastSheet(ctx) {
  let t = target(ctx);
  if (!t) return Promise.resolve(void 0);
  let guess = suggestedRanges(regionOf(t)), timeline = textInput(ctx, guess ? referenceShown(ctx, addressOf(guess.timeline)) : ""), values = textInput(ctx, guess ? referenceShown(ctx, addressOf(guess.values)) : ""), date1904 = !!t.workbook.date1904, suggestion = guess ? suggestForecastEnd(t.session, { sheet: t.sheet, ...guess }) : void 0, endText = suggestion ? suggestion.date ? serialToDate(suggestion.end, date1904).toISOString().slice(0, 10) : String(suggestion.end) : "", end = textInput(ctx, endText), interval = checkbox(ctx, "Confidence interval", true), level = numberInput(ctx, 95, 1, 99);
  level.setAttribute("aria-label", ctx.t("Confidence level (%)"));
  let seasonMode = radios(
    ctx,
    "Seasonality",
    [
      ["auto", "Detect automatically"],
      ["manual", "Set manually"]
    ],
    "auto"
  ), season = numberInput(ctx, 1, 0, 8760);
  season.setAttribute("aria-label", ctx.t("Season length"));
  let fill = select(
    ctx,
    [
      ["interpolate", "Interpolation"],
      ["zeros", "Zeros"]
    ],
    "interpolate"
  ), aggregate = select(
    ctx,
    FORECAST_AGGREGATIONS.map(([code, name]) => [String(code), name]),
    "1"
  ), statistics = checkbox(ctx, "Include forecast statistics", false), chart = select(
    ctx,
    [
      ["line", "Line chart"],
      ["column", "Column chart"]
    ],
    "line"
  );
  for (let control of [level, season])
    control.addEventListener("input", () => control.removeAttribute("aria-invalid"));
  let syncEnabled = () => {
    level.disabled = !interval.input.checked, season.disabled = seasonMode.get() !== "manual";
    for (let control of [level, season])
      control.disabled && control.removeAttribute("aria-invalid");
  };
  interval.input.addEventListener("change", syncEnabled);
  for (let input of seasonMode.inputs) input.addEventListener("change", syncEnabled);
  return syncEnabled(), loadXlsxChartEngine().catch(() => {
  }), showDialog(ctx, {
    name: "forecast-sheet",
    heading: "Create Forecast Worksheet",
    body: [
      field(ctx, "Timeline range:", timeline),
      field(ctx, "Values range:", values),
      field(ctx, "Forecast end:", end),
      row(ctx, interval.wrapper, level),
      fieldset(ctx, "Seasonality", seasonMode.element, field(ctx, "Season length", season)),
      field(ctx, "Fill missing points using:", fill),
      field(ctx, "Aggregate duplicates using:", aggregate),
      statistics.wrapper,
      field(ctx, "Chart type", chart)
    ],
    opened: () => end.focus(),
    submit: () => {
      let timelineRange = readRange(referenceTyped(ctx, timeline.value)), valuesRange = readRange(referenceTyped(ctx, values.value));
      if (!timelineRange || !valuesRange) {
        ctx.toast(ctx.t("Reference is not valid."), "warning"), (timelineRange ? values : timeline).focus();
        return;
      }
      let endValue = parseEnd(end.value, date1904);
      if (Number.isNaN(endValue)) {
        ctx.toast(ctx.t("Enter the forecast end as a date or a number."), "warning"), end.focus();
        return;
      }
      let create = () => {
        try {
          let result = createForecastSheet(t.session, {
            sheet: t.sheet,
            timeline: timelineRange,
            values: valuesRange,
            end: endValue,
            confidence: interval.input.checked ? level.valueAsNumber / 100 : null,
            seasonality: seasonMode.get() === "manual" ? season.valueAsNumber : "auto",
            fill: fill.value === "zeros" ? "zeros" : "interpolate",
            aggregate: Number(aggregate.value),
            statistics: statistics.input.checked,
            chart: chart.value === "column" ? "column" : "line"
          });
          return ctx.setActiveSheet(result.sheet), result.sheet;
        } catch (error) {
          if (!(error instanceof ForecastError)) throw error;
          let message = forecastMessage(error.problem);
          if (error.problem === "confidence") return invalid(ctx, level, message);
          if (error.problem === "seasonality") return invalid(ctx, season, message);
          ctx.toast(ctx.t(message), "warning");
          return;
        }
      };
      return xlsxChartEngineReady() ? create() : loadXlsxChartEngine().then(create);
    }
  });
}
var report = (ctx, error) => ctx.toast(ctx.t(error instanceof Error ? error.message : String(error)), "warning");
async function openScenarioSummary(ctx, t) {
  let kind = radios(ctx, "Report type", [["summary", "Scenario summary"]], "summary"), results = textInput(ctx, t.ws.scenarios?.sqref ?? "");
  return await showDialog(ctx, {
    name: "scenario-summary",
    heading: "Scenario Summary",
    body: [
      kind.element,
      field(ctx, "Result cells:", results),
      text(ctx, "Result cells are optional. Separate several references with commas.")
    ],
    opened: () => results.focus(),
    submit: () => {
      try {
        let sheet = createScenarioSummary(t.session, {
          sheet: t.sheet,
          resultCells: results.value
        });
        return ctx.setActiveSheet(sheet), sheet;
      } catch (error) {
        report(ctx, error);
        return;
      }
    }
  }) !== void 0;
}
async function openScenarioMerge(ctx, t) {
  let sources = t.workbook.sheets.flatMap(
    (sheet2, index) => index !== t.sheet && scenariosOf(sheet2).length ? [[String(index), sheet2.name]] : []
  );
  if (!sources.length)
    return ctx.toast(ctx.t("No other sheet has scenarios to merge."), "warning"), 0;
  let sheet = select(ctx, sources, sources[0][0], true);
  return await showDialog(ctx, {
    name: "scenario-merge",
    heading: "Merge Scenarios",
    body: [field(ctx, "Merge scenarios from sheet:", sheet)],
    opened: () => sheet.focus(),
    submit: () => {
      try {
        return t.session.mergeScenarios(t.sheet, Number(sheet.value));
      } catch (error) {
        report(ctx, error);
        return;
      }
    }
  }) ?? 0;
}

// src/xlsx/dialogs/scenario-manager.ts
async function editScenario(ctx, t, existing) {
  let name = textInput(ctx, existing?.scenario.name ?? ""), cells = textInput(
    ctx,
    existing ? referenceListShown(
      ctx,
      existing.scenario.cells.map((c) => c.ref),
      ","
    ) : referenceListShown(
      ctx,
      t.ranges.map((r) => formatRange(r)),
      ","
    )
  ), comment = textArea(ctx, existing?.scenario.comment ?? "", 3);
  comment.setAttribute("aria-label", ctx.t("Comment:"));
  let locked2 = checkbox(ctx, "Prevent changes", existing?.scenario.locked ?? true), hidden = checkbox(ctx, "Hide", existing?.scenario.hidden ?? false), draft = await showDialog(ctx, {
    name: "scenario-edit",
    heading: existing ? "Edit Scenario" : "Add Scenario",
    okLabel: "OK",
    body: [
      field(ctx, "Scenario name:", name),
      field(ctx, "Changing cells:", cells),
      (() => {
        let label = el(ctx, "label", "xve-field"), span = el(ctx, "span", "xve-field-label");
        return span.textContent = ctx.t("Comment:"), label.append(span, comment), label;
      })(),
      locked2.wrapper,
      hidden.wrapper
    ],
    opened: () => name.focus(),
    submit: () => ({
      name: name.value,
      cells: referenceListTyped(ctx, cells.value, ","),
      comment: comment.value
    })
  });
  if (!draft) return false;
  let probe = { ...draft, locked: locked2.input.checked, hidden: hidden.input.checked }, addresses = previewScenario(t.workbook, t.sheet, probe, existing?.index), inputs = /* @__PURE__ */ new Map(), body = addresses.map(({ ref, value }) => {
    let input = textInput(ctx, value);
    return inputs.set(ref, input), field(ctx, `${ref}:`, input);
  }), values = await showDialog(ctx, {
    name: "scenario-values",
    heading: "Scenario Values",
    body: [text(ctx, "Enter values for each of the changing cells."), ...body],
    opened: () => inputs.values().next().value?.focus(),
    submit: () => Object.fromEntries([...inputs].map(([ref, input]) => [ref, input.value]))
  });
  if (!values) return false;
  let full = { ...probe, values };
  return existing ? t.session.editScenario(t.sheet, existing.index, full) : t.session.addScenario(t.sheet, full), true;
}
function openScenarioManager(ctx) {
  let t = target(ctx);
  if (!t) return Promise.resolve(void 0);
  let list = listBox(
    ctx,
    "Scenarios:",
    () => describe(),
    () => {
      run("edit");
    }
  ), details = el(ctx, "div", "xve-note");
  details.setAttribute("aria-live", "polite");
  let add = button(ctx, "Add..."), edit = button(ctx, "Edit..."), del = button(ctx, "Delete"), merge = button(ctx, "Merge..."), summary = button(ctx, "Summary..."), scenarios = () => scenariosOf(t.ws), chosen = () => {
    let value = list.value();
    return value === void 0 ? void 0 : Number(value);
  };
  function describe() {
    let index = chosen(), scenario = index === void 0 ? void 0 : scenarios()[index];
    if (edit.disabled = del.disabled = !scenario, summary.disabled = !scenarios().length, !scenario) {
      details.textContent = scenarios().length ? ctx.t("Select a scenario to see its changing cells.") : ctx.t("No Scenarios defined. Choose Add to add scenarios.");
      return;
    }
    let parts = [
      `${ctx.t("Changing cells:")} ${scenario.cells.map((c) => c.ref).join(", ")}`,
      ...scenario.comment ? [`${ctx.t("Comment:")} ${scenario.comment}`] : []
    ];
    details.textContent = parts.join(`
`), details.style.whiteSpace = "pre-line";
  }
  let refresh = () => {
    list.setItems(scenarios().map((s, i) => [String(i), s.name])), describe();
  }, run = async (action) => {
    let index = chosen();
    try {
      if (action === "add") await editScenario(ctx, t, void 0);
      else if (index !== void 0) {
        let scenario = scenarios()[index];
        if (!scenario) return;
        action === "edit" ? await editScenario(ctx, t, { scenario, index }) : t.session.deleteScenario(t.sheet, index);
      }
    } catch (error) {
      ctx.toast(ctx.t(error instanceof Error ? error.message : String(error)), "error");
    }
    refresh();
  };
  add.addEventListener("click", () => {
    run("add");
  }), edit.addEventListener("click", () => {
    run("edit");
  }), del.addEventListener("click", () => {
    run("delete");
  }), merge.addEventListener("click", () => {
    openScenarioMerge(ctx, t).then(refresh);
  }), summary.addEventListener("click", () => {
    openScenarioSummary(ctx, t).then(refresh);
  }), refresh();
  let first = scenarios()[t.ws.scenarios?.show ?? 0] ? t.ws.scenarios?.show ?? 0 : 0;
  return scenarios().length && list.select(String(first)), showDialog(ctx, {
    name: "scenario-manager",
    heading: "Scenario Manager",
    okLabel: "Show",
    cancelLabel: "Close",
    buttons: [add, del, edit, merge, summary],
    body: [list.element, details],
    opened: () => list.element.focus(),
    // Show keeps the dialog open, as Excel does.
    submit: () => {
      let index = chosen();
      if (index === void 0) {
        ctx.toast(ctx.t("Select a scenario to show."), "warning");
        return;
      }
      t.session.showScenario(t.sheet, index);
    }
  }).then(() => {
  });
}
var report2 = (ctx, error) => ctx.toast(ctx.t(error instanceof Error ? error.message : String(error)), "warning");
async function addView(ctx, t) {
  let name = textInput(ctx, ""), print = checkbox(ctx, "Print settings", true), hidden = checkbox(ctx, "Hidden rows, columns and filter settings", true);
  return await showDialog(ctx, {
    name: "custom-view-add",
    heading: "Add View",
    body: [field(ctx, "Name:", name), print.wrapper, hidden.wrapper],
    opened: () => name.focus(),
    submit: () => {
      try {
        return t.session.addCustomView({
          name: name.value,
          includePrintSettings: print.input.checked,
          includeHiddenRowCol: hidden.input.checked
        }), !0;
      } catch (error) {
        report2(ctx, error);
        return;
      }
    }
  }) === true;
}
function openCustomViews(ctx) {
  let t = target(ctx);
  if (!t) return Promise.resolve(void 0);
  let list = listBox(
    ctx,
    "Views:",
    () => sync(),
    () => {
      show();
    }
  ), note = el(ctx, "div", "xve-note"), add = button(ctx, "Add..."), del = button(ctx, "Delete"), views = () => customViewsOf(t.workbook), chosen = () => {
    let guid = list.value();
    return views().find((v) => v.guid === guid);
  };
  function sync() {
    del.disabled = !chosen(), note.textContent = views().length ? "" : ctx.t("No custom views are saved.");
  }
  let refresh = () => {
    list.setItems(views().map((v) => [v.guid, v.name])), sync();
  }, show = () => {
    let view = chosen();
    if (!view)
      return ctx.toast(ctx.t("Select a view to show."), "warning"), false;
    try {
      return t.session.showCustomView(view.guid), !0;
    } catch (error) {
      return report2(ctx, error), false;
    }
  };
  return add.addEventListener("click", () => {
    addView(ctx, t).then(refresh);
  }), del.addEventListener("click", () => {
    let view = chosen();
    if (view) {
      try {
        t.session.deleteCustomView(view.guid);
      } catch (error) {
        report2(ctx, error);
      }
      refresh();
    }
  }), refresh(), showDialog(ctx, {
    name: "custom-views",
    heading: "Custom Views",
    okLabel: "Show",
    cancelLabel: "Close",
    buttons: [add, del],
    body: [list.element, note],
    opened: () => list.element.focus(),
    // Show closes the dialog, as in Excel; a missing choice keeps it open.
    submit: () => show() ? true : void 0
  }).then(() => {
  });
}
function openSheetViews(ctx) {
  let t = target(ctx);
  if (!t || ctx.readOnly() || ctx.collaborationActive?.() || t.ws.protection)
    return Promise.resolve(void 0);
  let { ws, sheet, session } = t, current = () => ctx.session() === session && target(ctx)?.ws === ws && !ctx.readOnly() && !ctx.collaborationActive?.() && !ws.protection, report3 = (error) => ctx.toast(ctx.t(error instanceof Error ? error.message : String(error)), "warning"), list = listBox(ctx, "Views:", () => sync()), note = el(ctx, "div", "xve-note"), add = button(ctx, "Add..."), rename = button(ctx, "Rename view"), update2 = button(ctx, "Update"), remove = button(ctx, "Delete"), selected2 = () => ws.namedSheetViews?.find((view) => view.id === list.value());
  function sync() {
    let view = selected2();
    rename.disabled = remove.disabled = !view, update2.disabled = !view?.filters || !!ws.activeNamedView, note.textContent = view && !view.filters ? ctx.t("This sheet view has filters or sorts that cannot be applied here.") : ctx.t(
      "Sheet views save filters and value sorts. Return to Default before changing the layout."
    );
  }
  function refresh(id) {
    list.setItems([
      ["", ctx.t("Default")],
      ...(ws.namedSheetViews ?? []).map((view) => [view.id, view.name])
    ]), list.select(id ?? ws.activeNamedView?.id ?? "");
  }
  async function nameView(existing) {
    let view = existing ? selected2() : void 0;
    if (existing && !view) return;
    let name = textInput(ctx, view?.name ?? ""), id = await showDialog(ctx, {
      name: "sheet-view-name",
      heading: existing ? "Rename view" : "Add View",
      body: [field(ctx, "Name:", name)],
      opened: () => {
        name.focus(), name.select();
      },
      submit: () => {
        if (current())
          try {
            return session.saveNamedSheetView(sheet, name.value, view?.id);
          } catch (error) {
            report3(error);
            return;
          }
      }
    });
    id && current() && refresh(id);
  }
  return add.addEventListener("click", () => {
    nameView(false);
  }), rename.addEventListener("click", () => {
    nameView(true);
  }), update2.addEventListener("click", () => {
    let view = selected2();
    if (!(!view || !current()))
      try {
        refresh(session.saveNamedSheetView(sheet, view.name, view.id, !0));
      } catch (error) {
        report3(error);
      }
  }), remove.addEventListener("click", () => {
    let view = selected2();
    if (!(!view || !current()))
      try {
        session.deleteNamedSheetView(sheet, view.id), refresh();
      } catch (error) {
        report3(error);
      }
  }), refresh(), showDialog(ctx, {
    name: "sheet-view",
    heading: "Sheet View",
    okLabel: "Show",
    cancelLabel: "Close",
    buttons: [add, rename, update2, remove],
    body: [list.element, note],
    opened: () => list.element.focus(),
    submit: () => {
      if (current())
        try {
          return session.showNamedSheetView(sheet, list.value() || void 0), !0;
        } catch (error) {
          report3(error);
          return;
        }
    }
  }).then(() => {
  });
}
var TYPES3 = [
  ["line", "Line"],
  ["column", "Column"],
  ["stacked", "Win/Loss"]
];
function openCreateSparklines(ctx, type = "line") {
  let t = target(ctx);
  if (!t) return Promise.resolve(void 0);
  let data = textInput(ctx), locations = textInput(ctx, rangeShown(ctx, t.range)), kind = select(ctx, TYPES3, type), dates = textInput(ctx);
  return showDialog(ctx, {
    name: "create-sparklines",
    heading: "Create Sparklines",
    body: [
      field(ctx, "Data Range:", data),
      field(ctx, "Location Range:", locations),
      field(ctx, "Sparkline Type:", kind),
      field(ctx, "Date Range (optional):", dates)
    ],
    opened: () => data.focus(),
    submit: () => {
      let typed = (text3) => usesR1C1(ctx) ? referenceTyped(ctx, text3) : text3, range2 = parseRange(referenceTyped(ctx, locations.value).replaceAll("$", ""));
      if (!range2) throw new Error("The reference is not valid.");
      return t.session.batch("Create sparklines", () => {
        t.session.createSparklineGroup(t.sheet, typed(data.value), range2, {
          type: kind.value
        }), dates.value.trim() && t.session.setSparklineDateRange(t.sheet, [range2], typed(dates.value));
      }), ctx.selection.set({ ranges: [range2], active: range2.start, anchor: range2.start }), true;
    }
  });
}
function openSparklineSettings(ctx) {
  let t = target(ctx), groups = t ? selectedSparklineGroups(t.ws, t.ranges) : [], group = groups[0];
  if (!t || !group) return Promise.resolve(void 0);
  let dates = textInput(ctx, group.dateAxis ? group.dateFormula ?? "" : "");
  groups.some(
    (entry) => entry.dateAxis !== group.dateAxis || entry.dateFormula !== group.dateFormula
  ) && (dates.value = "", dates.placeholder = ctx.t("Mixed"));
  let datesChanged = false;
  dates.addEventListener("input", () => {
    datesChanged = true;
  }), dates.addEventListener("change", () => {
    datesChanged = true;
  });
  let changes = /* @__PURE__ */ new Map(), track = (input, key, read) => {
    let changed = () => {
      input.dataset.mixed && input.value === "" ? changes.delete(key) : changes.set(key, read);
    };
    input.addEventListener("input", changed), input.addEventListener("change", changed);
  }, mixed = (input, key) => {
    if (groups.some((entry) => entry[key] !== group[key]))
      if (input.dataset.mixed = "true", input instanceof ctx.host.ownerDocument.defaultView.HTMLSelectElement) {
        let option = ctx.host.ownerDocument.createElement("option");
        option.value = "", option.textContent = ctx.t("Mixed"), input.prepend(option), input.value = "";
      } else input.type === "checkbox" ? (input.indeterminate = true, input.checked = false) : (input.value = "", input.placeholder = ctx.t("Mixed"));
  }, kind = select(ctx, TYPES3, group.type), width = numberInput(ctx, group.lineWeight, 0, 1584, 0.25), empty = select(
    ctx,
    [
      ["gap", "Gaps"],
      ["zero", "Zero"],
      ["span", "Connect data points"]
    ],
    group.displayEmptyCellsAs
  ), checks = [
    ["markers", "Markers"],
    ["high", "High Point"],
    ["low", "Low Point"],
    ["first", "First Point"],
    ["last", "Last Point"],
    ["negative", "Negative Points"]
  ].map(([key, label]) => ({ key, ...checkbox(ctx, label, group[key]) })), hidden = checkbox(ctx, "Show data in hidden rows and columns", group.displayHidden), axis = checkbox(ctx, "Show horizontal axis", group.displayXAxis), rtl = checkbox(ctx, "Plot right to left", group.rightToLeft), scales = [
    ["individual", "Individual"],
    ["group", "Same for all sparklines"],
    ["custom", "Custom"]
  ], minType = select(ctx, scales, group.minAxisType), maxType = select(ctx, scales, group.maxAxisType), min = numberInput(ctx, group.manualMin ?? 0, -1e308, 1e308, 0.1), max = numberInput(ctx, group.manualMax ?? 1, -1e308, 1e308, 0.1), updateLimits = () => {
    min.disabled = minType.value !== "custom", max.disabled = maxType.value !== "custom";
  };
  minType.addEventListener("change", updateLimits), maxType.addEventListener("change", updateLimits), updateLimits();
  let color = textInput(ctx, resolveColor(group.colorSeries, t.workbook.theme));
  color.type = "color";
  let negative = textInput(ctx, resolveColor(group.colorNegative, t.workbook.theme));
  negative.type = "color";
  let mixedColors = groups.some(
    (entry) => (resolveColor(entry.colorSeries, t.workbook.theme) ?? "#000000").toLowerCase() !== color.value.toLowerCase() || (resolveColor(entry.colorNegative, t.workbook.theme) ?? "#000000").toLowerCase() !== negative.value.toLowerCase()
  );
  for (let [input, key] of [
    [kind, "type"],
    [width, "lineWeight"],
    [empty, "displayEmptyCellsAs"],
    [hidden.input, "displayHidden"],
    [axis.input, "displayXAxis"],
    [rtl.input, "rightToLeft"],
    [minType, "minAxisType"],
    [maxType, "maxAxisType"],
    [min, "manualMin"],
    [max, "manualMax"]
  ])
    mixed(input, key);
  for (let check of checks)
    mixed(check.input, check.key), track(check.input, check.key, () => ({ [check.key]: check.input.checked }));
  return track(kind, "type", () => ({ type: kind.value })), track(width, "lineWeight", () => ({ lineWeight: Number(width.value) })), track(empty, "displayEmptyCellsAs", () => ({
    displayEmptyCellsAs: empty.value
  })), track(hidden.input, "displayHidden", () => ({ displayHidden: hidden.input.checked })), track(axis.input, "displayXAxis", () => ({ displayXAxis: axis.input.checked })), track(rtl.input, "rightToLeft", () => ({ rightToLeft: rtl.input.checked })), track(minType, "minAxisType", () => ({
    minAxisType: minType.value,
    ...minType.value === "custom" ? { manualMin: Number(min.value) } : {}
  })), track(maxType, "maxAxisType", () => ({
    maxAxisType: maxType.value,
    ...maxType.value === "custom" ? { manualMax: Number(max.value) } : {}
  })), track(min, "manualMin", () => ({ manualMin: Number(min.value) })), track(max, "manualMax", () => ({ manualMax: Number(max.value) })), track(color, "colorSeries", () => ({ colorSeries: { rgb: color.value.slice(1) } })), track(negative, "colorNegative", () => ({ colorNegative: { rgb: negative.value.slice(1) } })), updateLimits(), showDialog(ctx, {
    name: "sparkline-settings",
    heading: "Sparkline Settings",
    wide: true,
    body: [
      text(ctx, "Changes apply to the entire selected sparkline groups."),
      text(ctx, "Only changed settings are applied."),
      field(ctx, "Sparkline Type:", kind),
      field(ctx, "Line Weight:", width),
      field(ctx, "Date Range (optional):", dates),
      text(ctx, "Leave the date range empty for a general axis."),
      fieldset(ctx, "Show", ...checks.map((check) => check.wrapper)),
      fieldset(
        ctx,
        "Colors",
        field(ctx, "Sparkline Color:", color),
        field(ctx, "Negative Color:", negative),
        ...mixedColors ? [text(ctx, "Colors vary between selected groups.")] : []
      ),
      fieldset(
        ctx,
        "Axis",
        field(ctx, "Minimum Axis:", minType),
        field(ctx, "Minimum Value:", min),
        field(ctx, "Maximum Axis:", maxType),
        field(ctx, "Maximum Value:", max),
        axis.wrapper,
        rtl.wrapper
      ),
      field(ctx, "Empty Cells:", empty),
      hidden.wrapper
    ],
    submit: () => {
      let patch = {};
      for (let read of changes.values()) Object.assign(patch, read());
      if (minType.value !== "custom" && delete patch.manualMin, maxType.value !== "custom" && delete patch.manualMax, patch.minAxisType === "custom" && !min.value.trim() || patch.maxAxisType === "custom" && !max.value.trim())
        throw new Error("The sparkline axis limits are not valid.");
      return t.session.batch("Format sparklines", () => {
        datesChanged && t.session.setSparklineDateRange(t.sheet, t.ranges, dates.value), Object.keys(patch).length && t.session.setSparklineGroups(t.sheet, t.ranges, patch);
      }), true;
    }
  });
}
var FUNCTION_LABELS = {
  sum: "Sum",
  count: "Count",
  average: "Average",
  max: "Max",
  min: "Min",
  product: "Product",
  countNums: "Count Numbers",
  stdDev: "StdDev",
  stdDevp: "StdDevp",
  var: "Var",
  varp: "Varp"
};
function openPivotFieldSettings(ctx, initial) {
  let t = target(ctx), pivot = t ? pivotTableAt(t.ws, t.active) : void 0;
  if (!t || !pivot) return Promise.resolve(void 0);
  let names = pivotSubtotalFields(pivot);
  if (!names.length) return Promise.resolve(void 0);
  let chosen = select(
    ctx,
    names.map((name) => [name, name]),
    initial && names.includes(initial) ? initial : names[0],
    true
  ), mode = radios(
    ctx,
    "Subtotals",
    [
      ["auto", "Automatic"],
      ["none", "None"],
      ["custom", "Custom"]
    ],
    "auto"
  ), boxes = PIVOT_SUBTOTAL_ORDER.map((fn) => ({
    fn,
    box: checkbox(ctx, FUNCTION_LABELS[fn], false)
  })), list = fieldset(
    ctx,
    "Select one or more functions:",
    ...boxes.map((entry) => entry.box.wrapper)
  ), refresh = () => {
    for (let entry of boxes) entry.box.input.disabled = mode.get() !== "custom";
  }, load = () => {
    let current = fieldSubtotalFunctions(pivot, chosen.value);
    mode.set(current === "auto" ? "auto" : current.length ? "custom" : "none");
    for (let entry of boxes)
      entry.box.input.checked = current !== "auto" && current.includes(entry.fn);
    refresh();
  };
  chosen.addEventListener("change", load);
  for (let input of mode.inputs) input.addEventListener("change", refresh);
  return load(), showDialog(ctx, {
    name: "pivot-field-settings",
    heading: "Field Settings",
    body: [field(ctx, "Field:", chosen), mode.element, list],
    opened: () => chosen.focus(),
    submit: () => {
      assertPivotEditingAvailable(ctx);
      let functions = boxes.filter((entry) => entry.box.input.checked).map((entry) => entry.fn);
      if (mode.get() === "custom" && !functions.length)
        throw new Error("Choose at least one function.");
      let others = (pivot.fieldSubtotals ?? []).filter(
        (entry) => entry.field !== chosen.value
      ), next = mode.get() === "auto" ? others : [...others, { field: chosen.value, functions: mode.get() === "none" ? [] : functions }];
      return t.session.updatePivotTable(t.sheet, pivot.name, {
        fieldSubtotals: next,
        // The outer field's old on/off switch must not contradict the choice made here.
        ...chosen.value === pivot.rowField ? { subtotals: true } : {}
      }), true;
    }
  });
}
function openPivotGroup(ctx) {
  let t = target(ctx), pivot = t ? pivotTableAt(t.ws, t.active) : void 0;
  if (!t || !pivot) return Promise.resolve(void 0);
  let fields = pivotGroupableFields(pivot);
  if (!fields.length) return Promise.resolve(void 0);
  let chosen = select(
    ctx,
    fields.map((name) => [name, name]),
    fields[0],
    true
  ), start = numberInput(ctx, 0, -1e9, 1e9), end = numberInput(ctx, 0, -1e9, 1e9), by = numberInput(ctx, 1, 1, 1e9), load = () => {
    let group = defaultFieldGroup(pivot, chosen.value);
    start.value = String(group.start), end.value = String(group.end), by.value = String(group.by);
  };
  return chosen.addEventListener("change", load), load(), showDialog(ctx, {
    name: "pivot-group",
    heading: "Group Field",
    body: [
      field(ctx, "Field:", chosen),
      field(ctx, "Starting at:", start),
      field(ctx, "Ending at:", end),
      field(ctx, "By:", by)
    ],
    opened: () => start.focus(),
    submit: () => {
      assertPivotEditingAvailable(ctx);
      let group = {
        field: chosen.value,
        start: Number(start.value),
        end: Number(end.value),
        by: Number(by.value)
      }, others = (pivot.fieldGroups ?? []).filter((entry) => entry.field !== group.field);
      return t.session.updatePivotTable(t.sheet, pivot.name, { fieldGroups: [...others, group] }), true;
    }
  });
}
var UNIT_LABELS = {
  seconds: "Seconds",
  minutes: "Minutes",
  hours: "Hours",
  days: "Days",
  months: "Months",
  quarters: "Quarters",
  years: "Years"
}, shown2 = (serial2, date1904) => pivotSerialToIso(serial2, date1904).replace(/T00:00:00$/, "").replace("T", " ");
function openPivotGroupDates(ctx) {
  let t = target(ctx), pivot = t ? pivotTableAt(t.ws, t.active) : void 0, workbook = ctx.workbook();
  if (!t || !pivot || !workbook) return Promise.resolve(void 0);
  let date1904 = workbook.date1904, groupable = pivotGroupableDateFields(workbook, t.sheet, pivot), fields = [
    .../* @__PURE__ */ new Set([...(pivot.dateGroups ?? []).map((group) => group.field), ...groupable])
  ].filter((name) => pivot.fields.includes(name));
  if (!fields.length) return Promise.resolve(void 0);
  let chosen = select(
    ctx,
    fields.map((name) => [name, name]),
    fields[0],
    true
  ), autoStart = checkbox(ctx, "Auto", true), autoEnd = checkbox(ctx, "Auto", true), start = textInput(ctx), end = textInput(ctx), days = numberInput(ctx, 1, 1, 32767), units = PIVOT_DATE_UNITS.map((unit) => ({
    unit,
    box: checkbox(ctx, UNIT_LABELS[unit], false)
  })), selected2 = () => units.filter((entry) => entry.box.input.checked).map((entry) => entry.unit), refresh = () => {
    start.disabled = autoStart.input.checked, end.disabled = autoEnd.input.checked, days.disabled = selected2().join() !== "days", days.disabled && (days.value = "1");
  }, load = () => {
    let group = defaultDateGroup(pivot, chosen.value), existing = pivot.dateGroups?.find((entry) => entry.field === chosen.value);
    autoStart.input.checked = existing?.start === void 0, autoEnd.input.checked = existing?.end === void 0, start.value = shown2(group.start, date1904), end.value = shown2(
      existing?.end === void 0 && Number.isInteger(group.end) ? group.end - 1 : group.end,
      date1904
    );
    for (let entry of units)
      entry.box.input.checked = (existing?.by ?? ["months"]).includes(entry.unit);
    days.value = String(existing ? dateGroupDays(existing) : 1), refresh();
  };
  chosen.addEventListener("change", load);
  for (let input of [autoStart.input, autoEnd.input, ...units.map((entry) => entry.box.input)])
    input.addEventListener("change", refresh);
  load();
  let parse2 = (text3) => {
    let serial2 = pivotIsoToSerial(text3.trim().replace(" ", "T"), date1904);
    if (serial2 === void 0) throw new Error("Enter a valid date.");
    return serial2;
  };
  return showDialog(ctx, {
    name: "pivot-group-dates",
    heading: "Grouping",
    body: [
      field(ctx, "Field:", chosen),
      row(ctx, field(ctx, "Starting at:", start), autoStart.wrapper),
      row(ctx, field(ctx, "Ending at:", end), autoEnd.wrapper),
      fieldset(ctx, "By:", ...units.map((entry) => entry.box.wrapper)),
      field(ctx, "Number of days:", days)
    ],
    opened: () => chosen.focus(),
    submit: () => {
      assertPivotEditingAvailable(ctx);
      let by = selected2();
      if (!by.length) throw new Error("Choose at least one group.");
      let group = {
        field: chosen.value,
        by,
        ...autoStart.input.checked ? {} : { start: parse2(start.value) },
        ...autoEnd.input.checked ? {} : { end: parse2(end.value) },
        ...by.join() === "days" && Number(days.value) > 1 ? { days: Number(days.value) } : {}
      }, others = (pivot.dateGroups ?? []).filter((entry) => entry.field !== group.field);
      return t.session.updatePivotTable(t.sheet, pivot.name, { dateGroups: [...others, group] }), true;
    }
  });
}
function openInsertSlicer(ctx) {
  let t = target(ctx), source = slicerSourceAt(ctx);
  if (!t || !source) return Promise.resolve(void 0);
  let list = el(ctx, "div", "xve-checklist");
  list.setAttribute("role", "group"), list.setAttribute("aria-label", ctx.t("Fields"));
  let boxes = source.fields.map((name) => {
    let box = checkbox(ctx, name);
    return box.wrapper.querySelector("span").textContent = name, box.input.setAttribute("aria-label", name), list.append(box.wrapper), { name, input: box.input };
  });
  return showDialog(ctx, {
    name: "insert-slicer",
    heading: "Insert Slicers",
    body: [text(ctx, "Choose the fields you want to filter with slicers."), list],
    opened: () => boxes[0]?.input.focus(),
    submit: () => {
      let chosen = boxes.filter((box) => box.input.checked);
      if (!chosen.length) throw new Error("Choose at least one field.");
      let last;
      for (let box of chosen)
        last = t.session.insertSlicer(
          t.sheet,
          source.kind === "table" ? { kind: "table", table: source.table.name, column: box.name } : { kind: "pivot", pivot: source.pivot.name, field: box.name }
        );
      let index = t.ws.drawings.findIndex((d) => d.kind === "slicer" && d.name === last);
      return index >= 0 && ctx.selection.set({ drawing: index }), true;
    }
  });
}
function openSlicerSettings(ctx) {
  let t = target(ctx), found = activeSlicer(ctx);
  if (!t || !found) return Promise.resolve(void 0);
  let { slicer, cache } = found, name = textInput(ctx, slicer.name);
  name.disabled = true;
  let caption = textInput(ctx, slicer.caption ?? slicer.name), header = checkbox(ctx, "Display header", slicer.showCaption !== false), order = select(
    ctx,
    [
      ["ascending", "Ascending (A to Z)"],
      ["descending", "Descending (Z to A)"]
    ],
    cache.sortOrder ?? "ascending"
  ), hide = checkbox(ctx, "Hide items with no data", cache.hideNoData === true);
  return showDialog(ctx, {
    name: "slicer-settings",
    heading: "Slicer Settings",
    body: [
      field(ctx, "Name to use in formulas:", name),
      field(ctx, "Caption:", caption),
      header.wrapper,
      field(ctx, "Sort items:", order),
      hide.wrapper
    ],
    opened: () => caption.focus(),
    submit: () => (t.session.updateSlicer(slicer.name, {
      caption: caption.value,
      showCaption: header.input.checked,
      sortOrder: order.value,
      hideNoData: hide.input.checked
    }), true)
  });
}
function openReportConnections(ctx) {
  let t = target(ctx), found = activeSlicer(ctx), timeline = activeTimeline(ctx), cache = timeline?.cache.name ?? (found?.cache.source.kind === "pivot" ? found.cache.name : void 0);
  if (!t || !cache) return Promise.resolve(void 0);
  let book = t.session.workbook.slicers, ids = t.session.workbook.sheets.map((sheet) => sheet.sheetId), list = el(ctx, "div", "xve-checklist");
  list.setAttribute("role", "group"), list.setAttribute("aria-label", ctx.t("PivotTables"));
  let boxes = slicerConnections(t.session.workbook, cache).map((entry) => {
    let box = checkbox(ctx, entry.name, entry.connected), label = `${entry.name} (${entry.sheetName})`;
    return box.wrapper.querySelector("span").textContent = label, box.input.setAttribute("aria-label", label), list.append(box.wrapper), { entry, input: box.input };
  });
  return showDialog(ctx, {
    name: "report-connections",
    heading: "Report Connections",
    body: [
      text(
        ctx,
        timeline ? "Select the PivotTables to connect to this timeline." : "Select the PivotTables to connect to this slicer."
      ),
      list
    ],
    opened: () => boxes[0]?.input.focus(),
    submit: () => {
      let current = target(ctx);
      if (current?.session !== t.session || current.workbook.slicers !== book || current.workbook.sheets.length !== ids.length || ids.some((id, i) => current.workbook.sheets[i]?.sheetId !== id))
        throw new Error("The workbook changed. Reopen Report Connections.");
      return t.session.setSlicerConnections(
        cache,
        boxes.filter((box) => box.input.checked).map(({ entry }) => ({ sheet: entry.sheet, name: entry.name }))
      ), true;
    }
  });
}
function openInsertTimeline(ctx) {
  let t = target(ctx), source = timelineSourceAt(ctx);
  if (!t || !source) return Promise.resolve(void 0);
  let list = el(ctx, "div", "xve-checklist");
  list.setAttribute("role", "group"), list.setAttribute("aria-label", ctx.t("Fields"));
  let boxes = source.fields.map((name) => {
    let box = checkbox(ctx, name);
    return box.wrapper.querySelector("span").textContent = name, box.input.setAttribute("aria-label", name), list.append(box.wrapper), { name, input: box.input };
  });
  return showDialog(ctx, {
    name: "insert-timeline",
    heading: "Insert Timelines",
    body: [text(ctx, "Choose the date fields you want to filter with timelines."), list],
    opened: () => boxes[0]?.input.focus(),
    submit: () => {
      let chosen = boxes.filter((box) => box.input.checked);
      if (!chosen.length) throw new Error("Choose at least one field.");
      let last;
      for (let box of chosen)
        last = t.session.insertTimeline(t.sheet, { pivot: source.pivot.name, field: box.name });
      let index = t.ws.drawings.findIndex((d) => d.kind === "timeline" && d.name === last);
      return index >= 0 && ctx.selection.set({ drawing: index }), true;
    }
  });
}
function openTimelineSettings(ctx) {
  let t = target(ctx), found = activeTimeline(ctx);
  if (!t || !found) return Promise.resolve(void 0);
  let { timeline } = found, caption = textInput(ctx, timeline.caption ?? timeline.name), header = checkbox(ctx, "Display header", timeline.showHeader !== false), label = checkbox(ctx, "Show selection label", timeline.showSelectionLabel !== false), levels = checkbox(ctx, "Show time level", timeline.showTimeLevel !== false), scroll = checkbox(
    ctx,
    "Show horizontal scrollbar",
    timeline.showHorizontalScrollbar !== false
  ), level = select(
    ctx,
    [
      ["0", "Years"],
      ["1", "Quarters"],
      ["2", "Months"],
      ["3", "Days"]
    ],
    String(timeline.level)
  );
  return showDialog(ctx, {
    name: "timeline-settings",
    heading: "Timeline Settings",
    body: [
      field(ctx, "Caption:", caption),
      header.wrapper,
      label.wrapper,
      levels.wrapper,
      scroll.wrapper,
      field(ctx, "Time Level", level)
    ],
    opened: () => caption.focus(),
    submit: () => (t.session.updateTimeline(timeline.name, {
      caption: caption.value,
      showHeader: header.input.checked,
      showSelectionLabel: label.input.checked,
      showTimeLevel: levels.input.checked,
      showHorizontalScrollbar: scroll.input.checked,
      level: Number(level.value)
    }), true)
  });
}

// src/xlsx/host-fonts.ts
var NOTHING = { changed: false, families: [], failed: [] }, byHost = /* @__PURE__ */ new WeakMap();
async function hostPrintFontsOf(host) {
  return await byHost.get(host)?.printFonts() ?? [];
}
var XlsxHostFonts = class {
  #owner;
  #fonts;
  #loading;
  #ready = Promise.resolve(NOTHING);
  #option = void 0;
  /** The faces were removed because the element left the page. */
  #parked = false;
  constructor(owner) {
    this.#owner = owner, byHost.set(owner.host, this);
  }
  /** The host's value, as given. */
  get option() {
    return this.#option;
  }
  /** Registers `value` (unless the element is away) and lays text out again once it settles. */
  set option(value) {
    this.#option = value ?? void 0, this.#parked || this.#register(this.#option);
  }
  /** The latest registration, settled (what `load()` waits for). Never rejects. */
  get ready() {
    return this.#ready;
  }
  /** Families registered and loaded. */
  get families() {
    return this.#fonts?.families ?? [];
  }
  /**
   * The entries a print document can use: the byte and local URL entries as files (written as
   * `data:` rules), then the `FontFace` entries (added to its set), see `print-fonts.ts`.
   */
  async printFonts() {
    return this.#parked || !this.#fonts ? [] : this.#fonts.printFonts();
  }
  /** The element left the page for good: remove the faces until it is connected again. */
  park() {
    this.#parked || (this.#parked = true, this.#loading && this.#register(null));
  }
  /** The element is connected (again): register the option it holds. */
  resume() {
    this.#parked && (this.#parked = false, this.#register(this.#option));
  }
  /** The shared registration, loaded the first time there is something to register. */
  #load() {
    return this.#loading ??= import('./host-fonts-WHCFUIYS.js').then(({ createHostFonts }) => (this.#fonts = createHostFonts(() => this.#owner.host.ownerDocument?.fonts), this.#fonts)), this.#loading;
  }
  #register(value) {
    nameHostFonts(this, value), !(!this.#loading && !value?.length) && (this.#ready = this.#load().then((fonts) => fonts.set(value)).then(
      (result) => (result.changed && this.#owner.relayout(), result),
      () => NOTHING
    ));
  }
};

// src/xlsx/dialogs/print-preview.ts
function openPrintPreview(ctx) {
  let t = target(ctx);
  if (!t) return Promise.resolve(void 0);
  let layout = paginateWorksheet(t.workbook, t.sheet), fileName = ctx.host.fileName ?? t.ws.name, plain = buildPrintHtml(t.workbook, t.sheet, fileName, { locale: ctx.locale() }), html = plain, frame = ctx.host.ownerDocument.createElement("iframe");
  frame.title = ctx.t("Print Preview"), frame.setAttribute("sandbox", "allow-same-origin"), frame.srcdoc = html;
  let waitForFonts;
  hostPrintFontsOf(ctx.host).then(async (fonts) => {
    fonts.length && ([html, waitForFonts] = (await import('./print-fonts-Y5EOJPW5.js')).previewFonts(frame, plain, fonts));
  }), frame.style.cssText = "width:100%;height:60vh;border:1px solid var(--xve-border, var(--office-border, #ccc))";
  let page = 1, actualSize = false, previous = button(ctx, "Previous Page"), next = button(ctx, "Next Page"), zoom = button(ctx, "Actual Size"), count = text(ctx, "Page {page} of {count}", "xve-note", {
    page,
    count: layout.pages.length
  }), controls = ctx.host.ownerDocument.createElement("div");
  controls.style.cssText = "display:flex;align-items:center;gap:8px;flex-wrap:wrap", controls.append(previous, next, count, zoom);
  let update2 = () => {
    previous.disabled = page <= 1, next.disabled = page >= layout.pages.length, zoom.disabled = !layout.pages.length, count.textContent = ctx.t("Page {page} of {count}", {
      page: layout.pages.length ? page : 0,
      count: layout.pages.length
    }), zoom.textContent = ctx.t(actualSize ? "Fit Page" : "Actual Size");
    let doc = frame.contentDocument;
    if (!doc) return;
    let style2 = doc.getElementById("preview-controls");
    style2 || (style2 = doc.createElement("style"), style2.id = "preview-controls", style2.setAttribute("media", "screen"), doc.head.append(style2));
    let factor = actualSize ? 1 : Math.max(
      0.05,
      Math.min(
        1,
        (frame.clientWidth - 32) / layout.paperWidth,
        (frame.clientHeight - 32) / layout.paperHeight
      )
    );
    style2.textContent = `.xve-print-page{display:none;zoom:${factor}}.xve-print-page[data-page="${page}"]{display:block}`;
  };
  previous.addEventListener("click", () => {
    page--, update2();
  }), next.addEventListener("click", () => {
    page++, update2();
  }), zoom.addEventListener("click", () => {
    actualSize = !actualSize, update2();
  }), frame.addEventListener("load", update2), update2();
  let print = button(ctx, "Print", true);
  return print.disabled = !layout.pages.length, print.addEventListener("click", () => printHtml(ctx.host.ownerDocument, html, waitForFonts)), showDialog(ctx, {
    name: "print-preview",
    heading: "Print Preview",
    wide: true,
    okLabel: null,
    cancelLabel: "Close",
    buttons: [print],
    body: [
      text(ctx, "Pages: {count} | Scale: {scale}%", "xve-note", {
        count: layout.pages.length,
        scale: Math.round(layout.scale * 100)
      }),
      text(
        ctx,
        "Preview uses worksheet dimensions. Fonts and printer margins may change pagination in Excel."
      ),
      ...layout.warnings.map((warning) => text(ctx, warning)),
      controls,
      frame
    ]
  });
}

// src/xlsx/dialogs/register-tools.ts
var props = (value) => value && typeof value == "object" ? value : {};
function registerToolDialogs(ctx) {
  let d = ctx.dialogs;
  d.register("print-preview", (c) => openPrintPreview(c));
  let openPivot = async (c, mode) => {
    let { openPivotTable } = await import('./pivots-TPQTZICL.js');
    return openPivotTable(c, mode);
  };
  d.register("create-pivot-table", (c) => openPivot(c)), d.register("pivot-settings", (c) => openPivot(c, { kind: "settings" })), d.register(
    "pivot-field-filter",
    async (c) => (await import('./pivot-field-filter-FUZJNMX3.js')).openPivotFieldFilter(c)
  ), d.register(
    "pivot-chart-field",
    async (c, p) => (await import('./pivot-field-filter-FUZJNMX3.js')).openPivotChartField(c, props(p))
  ), d.register("pivot-group", (c) => openPivotGroup(c)), d.register("pivot-group-dates", (c) => openPivotGroupDates(c)), d.register(
    "pivot-field-settings",
    (c, p) => openPivotFieldSettings(c, props(p).field)
  ), d.register("insert-slicer", (c) => openInsertSlicer(c)), d.register("slicer-settings", (c) => openSlicerSettings(c)), d.register("report-connections", (c) => openReportConnections(c)), d.register("insert-timeline", (c) => openInsertTimeline(c)), d.register("timeline-settings", (c) => openTimelineSettings(c)), d.register(
    "create-sparklines",
    (c, p) => openCreateSparklines(c, props(p).type)
  ), d.register("sparkline-settings", (c) => openSparklineSettings(c)), d.register("insert-chart", async (c, p) => {
    let [{ openInsertChart }] = await Promise.all([import('./insert-chart-Y4OTI7L4.js'), loadChartUiKit()]);
    return openInsertChart(c, props(p));
  }), d.register("paste-special", (c) => openPasteSpecial(c)), d.register("page-setup", (c, p) => openPageSetup(c, props(p))), d.register("zoom", (c) => openZoom(c)), d.register("move-copy-sheet", (c) => openMoveCopySheet(c)), d.register("protect-sheet", (c) => openProtectSheet(c)), d.register("insert-cells", (c) => openCellShift(c, "insert")), d.register("delete-cells", (c) => openCellShift(c, "delete")), d.register("group", (c) => openOutlineAxis(c, "group")), d.register("ungroup", (c) => openOutlineAxis(c, "ungroup")), d.register(
    "custom-autofilter",
    (c, p) => openCustomAutoFilter(c, props(p))
  ), d.register("top10-filter", (c, p) => openTop10Filter(c, props(p))), d.register("remove-duplicates", (c) => openRemoveDuplicates(c)), d.register("text-to-columns", (c) => openTextToColumns(c)), d.register("subtotal", (c) => openSubtotal(c)), d.register("consolidate", (c) => openConsolidate(c)), d.register("advanced-filter", (c) => openAdvancedFilter(c)), d.register("goal-seek", (c) => openGoalSeek(c)), d.register("data-table", (c) => openDataTable(c)), d.register("forecast-sheet", (c) => openForecastSheet(c)), d.register("scenario-manager", (c) => openScenarioManager(c)), d.register("custom-views", (c) => openCustomViews(c)), d.register("sheet-view", (c) => openSheetViews(c)), d.register("edit-links", async (c) => (await import('./edit-links-KM5TVFV7.js')).openEditLinks(c)), d.register(
    "queries-connections",
    async (c) => (await import('./connections-LCVBUZK5.js')).openConnections(c)
  ), d.register("refresh-all", async (c) => (await import('./refresh-all-RZGB4Z3F.js')).refreshAll(c)), d.register(
    "get-data",
    async (c, p) => (await import('./get-data-YP2I2S4Y.js')).openGetData(c, props(p))
  ), d.register("symbol", (c) => openSymbol(c)), d.register("fill-series", (c) => openFillSeries(c)), d.register("create-table", (c, p) => openCreateTable(c, props(p)));
}
var MAX_WATCHES_AT_ONCE = 1e3, WATCH_CSS = `
.xve-watch{position:fixed;right:16px;bottom:40px;width:min(640px,92vw);height:240px;min-width:280px;min-height:140px;z-index:40;
	display:flex;flex-direction:column;resize:both;overflow:hidden;box-sizing:border-box;
	background:var(--xve-background,var(--office-background,#fff));color:var(--xve-foreground,var(--office-foreground,#201f1e));
	border:1px solid var(--xve-border,var(--office-border,#c8c6c4));border-radius:var(--xve-radius,var(--office-radius,4px));
	box-shadow:0 6px 24px rgba(0,0,0,.25);font:12px/1.4 var(--xve-font,var(--office-font,system-ui,sans-serif))}
.xve-watch[hidden]{display:none}
.xve-watch-head{display:flex;align-items:center;justify-content:space-between;padding:4px 8px;font-weight:600;
	border-bottom:1px solid var(--xve-border,var(--office-border,#c8c6c4))}
.xve-watch-bar{display:flex;gap:6px;padding:4px 8px}
.xve-watch-scroll{flex:1;overflow:auto}
.xve-watch table{border-collapse:collapse;width:100%}
.xve-watch th,.xve-watch td{text-align:left;padding:2px 8px;border-bottom:1px solid var(--xve-border,var(--office-border,#e1dfdd));white-space:nowrap;
	max-width:220px;overflow:hidden;text-overflow:ellipsis}
.xve-watch th{position:sticky;top:0;background:var(--xve-muted,var(--office-muted,#f3f2f1))}
.xve-watch tr[aria-selected=true]{background:var(--xve-accent,var(--office-selected,#e1ecf7))}
`, COLUMNS = ["Book", "Sheet", "Name", "Cell", "Value", "Formula"];
function openAddWatch(ctx) {
  let selection = ctx.selection.get(), range2 = selection.ranges[0] ?? { start: selection.active, end: selection.active }, input = textInput(
    ctx,
    `${ctx.workbook()?.sheets[ctx.activeSheet()]?.name ?? ""}!${rangeShown(ctx, range2)}`
  );
  showDialog(ctx, {
    name: "add-watch",
    heading: "Add Watch",
    okLabel: "Add",
    body: [field(ctx, "Choose the cells that you would like to watch the value of:", input)],
    opened: () => input.select(),
    submit: () => {
      let target52 = resolveReference(ctx, input.value, 0, r1c1Base(ctx));
      if (!target52) {
        input.focus();
        return;
      }
      let added = 0;
      for (let row2 = target52.range.start.row; row2 <= target52.range.end.row; row2++)
        for (let col = target52.range.start.col; col <= target52.range.end.col; col++) {
          if (added++ >= MAX_WATCHES_AT_ONCE) return true;
          addWatch(ctx, { sheet: target52.sheet, row: row2, col });
        }
      return true;
    }
  });
}
function mountWatchWindow(ctx) {
  ensureStyle(ctx.root, "xve-watch", WATCH_CSS);
  let panel3 = el(ctx, "div", "xve-watch");
  panel3.setAttribute("role", "dialog"), panel3.dataset.part = "watch-window", panel3.hidden = true;
  let head = el(ctx, "div", "xve-watch-head"), title = el(ctx, "span");
  title.textContent = ctx.t("Watch Window");
  let closeBtn = button(ctx, "Close");
  head.append(title, closeBtn);
  let bar = el(ctx, "div", "xve-watch-bar"), add = button(ctx, "Add Watch..."), del = button(ctx, "Delete Watch");
  bar.append(add, del);
  let scroll = el(ctx, "div", "xve-watch-scroll");
  panel3.append(head, bar, scroll), ctx.root.append(panel3);
  let selected2 = -1, render = () => {
    let state = auditState(ctx);
    if (panel3.hidden = !state.watchOpen, !state.watchOpen) return;
    title.textContent = ctx.t("Watch Window");
    let workbook = ctx.workbook(), doc = ctx.host.ownerDocument, table = doc.createElement("table"), headRow = table.createTHead().insertRow();
    for (let name of COLUMNS) {
      let th = doc.createElement("th");
      th.textContent = ctx.t(name), headRow.append(th);
    }
    let body = table.createTBody(), book = ctx.host.fileName || "Book1";
    state.watches.forEach((watch, index) => {
      if (!workbook || !watchExists(workbook, watch)) return;
      let info = describeWatch(workbook, watch), row2 = body.insertRow();
      row2.setAttribute("aria-selected", String(index === selected2));
      for (let value of [
        book,
        info.sheet,
        info.name,
        info.cell,
        watchValueText(info.value),
        info.formula
      ]) {
        let td = row2.insertCell();
        td.textContent = value, td.title = value;
      }
      row2.addEventListener("click", () => {
        selected2 = index, render();
      }), row2.addEventListener(
        "dblclick",
        () => selectOn(ctx, watch.sheet, { start: watch, end: watch })
      );
    }), scroll.replaceChildren(table), del.disabled = !state.watches[selected2];
  };
  add.addEventListener("click", () => openAddWatch(ctx)), del.addEventListener("click", () => {
    let watch = auditState(ctx).watches[selected2];
    watch && removeWatch(ctx, watch), selected2 = -1;
  }), closeBtn.addEventListener("click", () => setWatchWindowOpen(ctx, false));
  let offAudit = onAuditChange(ctx, render), offModel = ctx.onModelChange(render);
  return render(), () => {
    offAudit(), offModel(), panel3.remove();
  };
}

// src/xlsx/dialogs/index.ts
function registerDialogs(ctx) {
  registerSimpleDialogs(ctx), registerNavigationDialogs(ctx), registerToolDialogs(ctx), registerFormatCellsDialogs(ctx), registerRuleDialogs(ctx), mountWatchWindow(ctx);
}
var kit, loading2, loadedSmartArtKit = () => kit;
function loadSmartArtKit() {
  return loading2 ??= Promise.all([import('./smartart-kit-JDIOGYIZ.js'), loadXlsxSmartArtEngine()]).then(
    ([module]) => kit = module,
    (error) => {
      throw loading2 = void 0, error;
    }
  ), loading2;
}

// src/xlsx/smartart-controller.ts
var DEFAULT_SIZE = { width: 480, height: 280 }, styleLibrary, styleLibraryLoad, loadStyleLibrary = () => styleLibraryLoad ??= import('ooxml-core/diagram/builtin').then(
  (module) => styleLibrary = module
), ICONS = {
  addAfter: "smartArtAddShape",
  addBefore: "smartArtAddShape",
  addAbove: "smartArtAddShape",
  addBelow: "smartArtAddShape",
  textPane: "smartArtTextPane",
  promote: "smartArtPromote",
  demote: "smartArtDemote",
  moveUp: "smartArtMoveUp",
  moveDown: "smartArtMoveDown",
  changeLayout: "smartArtLayout"
}, smartArtCommandId = (key) => `smartart.${key}`, slots = /* @__PURE__ */ new WeakMap(), controllerOf = (ctx) => slots.get(ctx)?.controller;
function ensureController(ctx) {
  let slot = slots.get(ctx);
  if (slot)
    return slot.controller ? Promise.resolve(slot.controller) : (slot.ready ??= loadSmartArtKit().then(
      (kit2) => slot.controller ??= new XlsxSmartArtController(ctx, kit2, slot.pane),
      (error) => {
        throw slot.ready = void 0, error;
      }
    ), slot.ready);
}
var XlsxSmartArtController = class {
  constructor(ctx, kit2, pane) {
    this.ctx = ctx;
    this.kit = kit2;
    this.text = new kit2.SmartArtTextPaneController(
      ctx.host.ownerDocument,
      {
        nodes: () => activeSmartArt(ctx)?.smartArt.nodes,
        edit: (edit) => {
          let t = target(ctx), found = activeSmartArt(ctx);
          if (!t || !found || ctx.readOnly()) return;
          let result = t.session.editSmartArt(t.sheet, found.index, edit);
          return result.changed ? result.nodeId ?? "" : void 0;
        },
        setText: (id, text3) => {
          let t = target(ctx), found = activeSmartArt(ctx);
          t && found && !ctx.readOnly() && t.session.editSmartArt(t.sheet, found.index, { kind: "text", nodeId: id, text: text3 });
        },
        toggled: (open) => {
          ctx.requestRender(), open || ctx.grid()?.focus();
        }
      },
      "xve-smartart-text-pane",
      pane
    ), this.relocalize();
  }
  ctx;
  kit;
  text;
  run(key) {
    if (key === "textPane") return this.text.setOpen(!this.text.open);
    if (key === "changeLayout") return void this.relayout();
    this.text.runCommand(key), this.ctx.grid()?.focus();
  }
  async definitions() {
    return import('ooxml-core/diagram/builtin');
  }
  async layoutOf(preset) {
    let builtin = await this.definitions(), layoutId = builtin.builtinLayoutIdForPreset(preset.layout);
    if (!layoutId) throw new Error("The SmartArt layouts could not be loaded.");
    return { builtin, layoutId, layoutXml: builtin.loadBuiltinSmartArtLayoutXml(layoutId) };
  }
  async insert() {
    let ctx = this.ctx, preset = await this.kit.chooseSmartArt(ctx), t = target(ctx);
    if (!preset || !t || ctx.readOnly()) return;
    let { builtin, layoutId, layoutXml } = await this.layoutOf(preset), index = t.session.insertSmartArt(t.sheet, {
      anchor: pictureAnchorAt(t.active, DEFAULT_SIZE.width, DEFAULT_SIZE.height),
      layoutId,
      family: preset.family,
      layoutXml,
      colorsId: builtin.BUILTIN_SMARTART_COLORS_ID,
      colorsXml: builtin.BUILTIN_SMARTART_COLORS_XML,
      quickStyleId: builtin.BUILTIN_SMARTART_QUICK_STYLE_ID,
      quickStyleXml: builtin.BUILTIN_SMARTART_QUICK_STYLE_XML,
      // Excel starts every shape empty, showing its "[Text]" placeholder.
      items: preset.defaultItems.map(() => "")
    });
    ctx.selection.set({ drawing: index }), this.text.select(activeSmartArt(ctx)?.smartArt.nodes[0]?.id ?? null), this.text.setOpen(true);
  }
  async relayout() {
    let ctx = this.ctx, preset = await this.kit.chooseSmartArt(ctx), t = target(ctx), found = activeSmartArt(ctx);
    if (!preset || !t || !found || ctx.readOnly()) return;
    let { layoutId, layoutXml } = await this.layoutOf(preset);
    t.session.changeSmartArtLayout(t.sheet, found.index, {
      layoutId,
      family: preset.family,
      layoutXml
    });
  }
  refresh() {
    this.text.sync();
  }
  relocalize() {
    this.text.setLabels((key) => this.ctx.t(key));
  }
};
function createSmartArtController(ctx) {
  let pane = ctx.host.ownerDocument.createElement("office-ui-smartart-text-pane");
  return pane.className = "xve-smartart-text-pane", pane.hidden = true, slots.set(ctx, { pane }), {
    element: pane,
    refresh: () => controllerOf(ctx)?.refresh(),
    relocalize: () => controllerOf(ctx)?.relocalize(),
    /** A new workbook: the pane closes. */
    reset: () => controllerOf(ctx)?.text.reset()
  };
}
function smartArtCommands() {
  return [
    ...DIAGRAM_DESIGN_COMMANDS.map(
      (command) => editing({
        id: smartArtCommandId(command.key),
        label: command.label,
        icon: icon(ICONS[command.key]),
        lock: "objects",
        enabled: (ctx) => !!activeSmartArt(ctx),
        ...command.key === "textPane" ? { checked: (ctx) => controllerOf(ctx)?.text.open ?? false } : {},
        run: async (ctx) => (await ensureController(ctx))?.run(command.key)
      })
    ),
    ...["colors", "style"].map(
      (kind) => editing({
        id: `smartart.${kind}`,
        label: kind === "colors" ? "Change Colors" : "SmartArt Styles",
        icon: icon("smartArt"),
        lock: "objects",
        enabled: (ctx) => {
          let active2 = !!activeSmartArt(ctx);
          return active2 && !styleLibrary && loadStyleLibrary().catch(() => {
          }), active2;
        },
        run: async (ctx, arg) => {
          let found = activeSmartArt(ctx), t = target(ctx);
          if (!found || !t || typeof arg != "string") return;
          let [{ builtinSmartArtFormatChange }, kit2] = await Promise.all([
            styleLibrary ?? loadStyleLibrary(),
            loadSmartArtKit()
          ]), id = kit2.appliedDiagramNativeId(kind, `${kind}/${arg}`), choice = kind === "colors" ? kit2.findDiagramNativeColor(id) : kit2.findDiagramNativeStyle(id);
          choice && t.session.formatSmartArt(
            t.sheet,
            found.index,
            builtinSmartArtFormatChange(kind, choice.uniqueId)
          );
        }
      })
    ),
    editing({
      id: "insert.smartart",
      label: "SmartArt",
      icon: icon("smartArt"),
      lock: "objects",
      run: async (ctx) => {
        try {
          await (await ensureController(ctx))?.insert();
        } catch (error) {
          ctx.toast(ctx.t(error instanceof Error ? error.message : String(error)), "error");
        }
      }
    })
  ];
}
var PIXELS_PER_INCH = 96, inches = (px) => (px / PIXELS_PER_INCH).toFixed(2);
function update(ctx, patch) {
  let t = target(ctx), found = activeSlicer(ctx);
  if (!(!t || !found))
    try {
      t.session.updateSlicer(found.slicer.name, patch);
    } catch (error) {
      ctx.toast(ctx.t(error instanceof Error ? error.message : String(error)), "warning");
    }
}
function resize(ctx, size) {
  let t = target(ctx), found = activeSlicer(ctx);
  !t || !found || t.session.setDrawingAnchor(
    t.sheet,
    found.index,
    resizedFrameAnchor(t.ws, found.frame.anchor, size)
  );
}
var inchValue = (raw) => {
  let value = Number(String(raw ?? "").replace(",", "."));
  return Number.isFinite(value) && value > 0 ? value * PIXELS_PER_INCH : void 0;
}, SLICER_SIZE_OPTIONS = ["0.50", "1.00", "1.50", "2.00", "2.50", "3.00", "4.00", "5.00"], slicerStyleGalleryItems = (ctx) => SLICER_STYLE_NAMES.map((name) => {
  let { family, index } = slicerStyleLabel(name);
  return {
    id: name,
    label: ctx.t("{family} {n}", { family: ctx.t(family), n: index }),
    preview: slicerStylePreview(
      name,
      ctx.workbook()?.theme ?? { colors: [], majorFont: "", minorFont: "" }
    )
  };
});
function updateTimeline(ctx, patch) {
  let t = target(ctx), found = activeTimeline(ctx);
  if (!(!t || !found))
    try {
      t.session.updateTimeline(found.timeline.name, patch);
    } catch (error) {
      ctx.toast(ctx.t(error instanceof Error ? error.message : String(error)), "warning");
    }
}
function slicerCommands() {
  let slicerCmd = (command) => editing({
    ...command,
    lock: "objects",
    enabled: (ctx) => !!activeSlicer(ctx) && (command.enabled?.(ctx) ?? true)
  }), timelineCmd = (command) => editing({
    ...command,
    lock: "objects",
    enabled: (ctx) => !!activeTimeline(ctx) && (command.enabled?.(ctx) ?? true)
  });
  return [
    editing({
      id: "insert.timeline",
      label: "Timeline",
      icon: icon("slicer"),
      lock: "objects",
      enabled: (ctx) => !!timelineSourceAt(ctx),
      run: (ctx) => {
        ctx.dialogs.open("insert-timeline");
      }
    }),
    timelineCmd({
      id: "timeline.settings",
      label: "Timeline Settings",
      icon: icon("slicer"),
      run: (ctx) => {
        ctx.dialogs.open("timeline-settings");
      }
    }),
    timelineCmd({
      id: "timeline.report-connections",
      label: "Report Connections",
      icon: icon("slicer"),
      run: (ctx) => {
        ctx.dialogs.open("report-connections");
      }
    }),
    timelineCmd({
      id: "timeline.level",
      label: "Time Level",
      icon: icon("slicer"),
      value: (ctx) => String(activeTimeline(ctx)?.timeline.level ?? 2),
      run: (ctx, arg) => updateTimeline(ctx, { level: Math.round(Number(arg)) })
    }),
    timelineCmd({
      id: "timeline.delete",
      label: "Delete Timeline",
      icon: icon("clear"),
      run: (ctx) => {
        let t = target(ctx), found = activeTimeline(ctx);
        t && found && t.session.deleteTimeline(found.timeline.name);
      }
    }),
    editing({
      id: "insert.slicer",
      label: "Slicer",
      icon: icon("slicer"),
      lock: "objects",
      enabled: (ctx) => !!slicerSourceAt(ctx),
      run: (ctx) => {
        ctx.dialogs.open("insert-slicer");
      }
    }),
    slicerCmd({
      id: "slicer.settings",
      label: "Slicer Settings",
      icon: icon("slicer"),
      run: (ctx) => {
        ctx.dialogs.open("slicer-settings");
      }
    }),
    slicerCmd({
      id: "slicer.report-connections",
      label: "Report Connections",
      icon: icon("slicer"),
      enabled: (ctx) => activeSlicer(ctx)?.cache.source.kind === "pivot",
      run: (ctx) => {
        ctx.dialogs.open("report-connections");
      }
    }),
    slicerCmd({
      id: "slicer.style",
      label: "Slicer Styles",
      icon: icon("slicer"),
      run: (ctx, arg) => update(ctx, { style: String(arg) })
    }),
    slicerCmd({
      id: "slicer.columns",
      label: "Columns",
      icon: icon("slicer"),
      value: (ctx) => String(activeSlicer(ctx)?.slicer.columnCount ?? 1),
      run: (ctx, arg) => update(ctx, { columnCount: Math.round(Number(arg)) })
    }),
    slicerCmd({
      id: "slicer.button-height",
      label: "Button Height",
      icon: icon("slicer"),
      value: (ctx) => {
        let emu = activeSlicer(ctx)?.slicer.rowHeight;
        return inches(emu === void 0 ? 26.44 : emu / 9525);
      },
      run: (ctx, arg) => {
        let px = inchValue(arg);
        px !== void 0 && update(ctx, { rowHeight: pixelsToEmu(px) });
      }
    }),
    slicerCmd({
      id: "slicer.height",
      label: "Height",
      icon: icon("slicer"),
      value: (ctx) => {
        let t = target(ctx), found = activeSlicer(ctx);
        return t && found ? inches(anchorToPixelBox(t.ws, found.frame.anchor).h) : "";
      },
      run: (ctx, arg) => resize(ctx, { height: inchValue(arg) })
    }),
    slicerCmd({
      id: "slicer.width",
      label: "Width",
      icon: icon("slicer"),
      value: (ctx) => {
        let t = target(ctx), found = activeSlicer(ctx);
        return t && found ? inches(anchorToPixelBox(t.ws, found.frame.anchor).w) : "";
      },
      run: (ctx, arg) => resize(ctx, { width: inchValue(arg) })
    }),
    slicerCmd({
      id: "slicer.delete",
      label: "Delete Slicer",
      icon: icon("clear"),
      run: (ctx) => {
        let t = target(ctx), found = activeSlicer(ctx);
        t && found && t.session.deleteSlicer(found.slicer.name);
      }
    })
  ];
}
var INSERTIONS = [
  ["model3d", "3D Models", "insert.3d-models"],
  ["object", "Object", "insert.object"]
];
async function insertLocal(ctx, kind) {
  let current = target(ctx);
  if (!current) return;
  let { pickLocalModelObject, localObjectIconBytes } = await import('./local-model-object-QBAMIITU.js'), live = () => {
    let active2 = target(ctx);
    return !ctx.readOnly() && active2?.session === current.session && active2.ws === current.ws && !sheetLocked(ctx, "objects");
  };
  if (!live()) return;
  let t = (key) => ctx.t(key), error = t(kind === "model3d" ? "Choose a self-contained GLB model." : "Choose a valid Word, Excel or PowerPoint file.");
  try {
    let item = await pickLocalModelObject(ctx.root, kind, {
      heading: t(kind === "model3d" ? "3D Models" : "Insert Object"),
      browse: t("Browse..."),
      close: t("Close"),
      cancel: t("Cancel"),
      insert: t("Insert"),
      error
    });
    if (!item || !live()) return;
    let bytes = new Uint8Array(item.bytes), preview = localObjectIconBytes(item), size = kind === "model3d" ? 160 : 96, anchor = pictureAnchorAt(current.active, size, size), drawing = current.session.insertLocalObject(current.sheet, {
      ...item,
      bytes,
      preview,
      anchor
    });
    ctx.selection.set({ drawing });
  } catch {
    ctx.toast(error, "error");
  }
}
function selectedEmbeddedObject(ctx) {
  let current = target(ctx), index = ctx.selection.get().drawing, drawing = index === void 0 ? void 0 : current?.ws.drawings[index];
  return drawing?.kind === "embeddedObject" ? drawing : void 0;
}
function localObjectCommands() {
  return [
    ...INSERTIONS.map(
      ([kind, label, id]) => editing({
        id,
        label,
        icon: kind === "model3d" ? icon("picture") : "open",
        lock: "objects",
        run: (ctx) => insertLocal(ctx, kind)
      })
    ),
    {
      id: "drawing.download-embedded",
      label: "Download Embedded File",
      icon: "save",
      enabled: (ctx) => !!selectedEmbeddedObject(ctx),
      run: (ctx) => {
        let drawing = selectedEmbeddedObject(ctx);
        if (!drawing) return;
        let bytes = ctx.session()?.workbook.source?.parts.get(drawing.partName);
        if (!bytes) return;
        let extension = drawing.partName.split(".").pop(), name = extension && !drawing.name.toLowerCase().endsWith("." + extension) ? drawing.name + "." + extension : drawing.name;
        downloadBytes(ctx.host.ownerDocument, bytes, name, drawing.contentType);
      }
    }
  ];
}
var QUICK_RULES = [
  ["greaterThan", "Greater Than..."],
  ["lessThan", "Less Than..."],
  ["between", "Between..."],
  ["equal", "Equal To..."],
  ["containsText", "Text that Contains..."],
  ["timePeriod", "A Date Occurring..."],
  ["duplicateValues", "Duplicate Values..."],
  ["top10", "Top 10 Items..."],
  ["top10Percent", "Top 10%..."],
  ["bottom10", "Bottom 10 Items..."],
  ["bottom10Percent", "Bottom 10%..."],
  ["aboveAverage", "Above Average..."],
  ["belowAverage", "Below Average..."]
];
function addRule(ctx, rule2) {
  let t = target(ctx);
  t && t.session.addConditionalFormat(t.sheet, { ranges: t.ranges, rules: [rule2] });
}
function styleCommands() {
  return [
    editing({
      id: "home.cf-quick",
      label: "Highlight Cells Rules",
      icon: icon("conditional"),
      lock: "formatCells",
      run: (ctx, arg) => {
        ctx.dialogs.open("cf-quick", { kind: typeof arg == "string" ? arg : "greaterThan" });
      }
    }),
    editing({
      id: "home.cf-data-bar",
      label: "Data Bars",
      icon: icon("conditional"),
      lock: "formatCells",
      run: (ctx, arg) => {
        let preset = DATA_BAR_COLORS.find(([id]) => id === arg) ?? DATA_BAR_COLORS[0];
        preset && addRule(ctx, dataBarRule(preset[2]));
      }
    }),
    editing({
      id: "home.cf-color-scale",
      label: "Color Scales",
      icon: icon("conditional"),
      lock: "formatCells",
      run: (ctx, arg) => {
        let preset = COLOR_SCALES.find(([id]) => id === arg) ?? COLOR_SCALES[0];
        preset && addRule(ctx, colorScaleRule(preset[2]));
      }
    }),
    editing({
      id: "home.cf-icon-set",
      label: "Icon Sets",
      icon: icon("conditional"),
      lock: "formatCells",
      run: (ctx, arg) => addRule(ctx, iconSetRule(typeof arg == "string" ? arg : "3Arrows"))
    }),
    editing({
      id: "home.cf-new-rule",
      label: "New Rule...",
      icon: icon("conditional"),
      lock: "formatCells",
      run: (ctx) => {
        ctx.dialogs.open("cf-rule");
      }
    }),
    editing({
      id: "home.cf-clear-selection",
      label: "Clear Rules from Selected Cells",
      icon: icon("clear"),
      lock: "formatCells",
      run: (ctx) => {
        let t = target(ctx);
        t && t.session.batch("Clear rules", () => {
          for (let range2 of t.ranges) t.session.clearConditionalFormats(t.sheet, range2);
        });
      }
    }),
    editing({
      id: "home.cf-clear-sheet",
      label: "Clear Rules from Entire Sheet",
      icon: icon("clear"),
      lock: "formatCells",
      run: (ctx) => {
        let t = target(ctx);
        t && t.session.clearConditionalFormats(t.sheet);
      }
    }),
    editing({
      id: "home.cf-manage",
      label: "Manage Rules...",
      icon: icon("conditional"),
      lock: "formatCells",
      run: (ctx) => {
        ctx.dialogs.open("cf-manager");
      }
    }),
    editing({
      id: "home.format-as-table",
      label: "Format as Table",
      icon: icon("formatTable"),
      lock: false,
      run: (ctx, arg) => {
        let styleName = typeof arg == "string" ? arg : "TableStyleMedium2", t = target(ctx);
        if (!t) return;
        let table = tableAt(t.ws, t.active);
        if (table) return t.session.updateTable(t.sheet, table.name, { styleName });
        ctx.dialogs.open("create-table", { styleName });
      }
    }),
    editing({
      id: "home.cell-styles",
      label: "Cell Styles",
      icon: icon("cellStyles"),
      lock: "formatCells",
      run: (ctx, arg) => {
        let t = target(ctx);
        t && typeof arg == "string" && t.session.applyCellStyle(t.sheet, t.ranges, arg);
      }
    })
  ];
}
var tableStyleGalleryItems = (ctx) => TABLE_STYLES.map((info) => ({
  id: info.name,
  label: ctx.t("{family} Style {n}", { family: ctx.t(info.family), n: info.index }),
  preview: tableStylePreview(
    info,
    ctx.workbook()?.theme ?? { colors: [], majorFont: "", minorFont: "" }
  )
})), cellStyleGalleryItems = (ctx) => cellStyleItems(ctx.workbook()).map((item) => ({ ...item, label: ctx.t(item.label) }));

// src/xlsx/ribbon/tabs/contextual.ts
function graphicsFormatTab() {
  return {
    id: "graphics-format",
    label: "Graphics Format",
    contextual: (ctx) => !!selectedSvg(ctx),
    groups: [
      {
        id: "graphics-fill",
        label: "Graphics Styles",
        controls: [{ kind: "button", command: "drawing.graphics-fill", size: "large" }]
      }
    ]
  };
}
function embeddedObjectTab() {
  return {
    id: "embedded-object",
    label: "Embedded Object",
    contextual: (ctx) => !!selectedEmbeddedObject(ctx),
    groups: [
      {
        id: "embedded-object",
        label: "Embedded Object",
        controls: [{ kind: "button", command: "drawing.download-embedded", size: "large" }]
      }
    ]
  };
}
function tableDesignTab() {
  return {
    id: "table-design",
    label: "Table Design",
    contextual: (ctx) => !!activeTable(ctx),
    groups: [
      {
        id: "properties",
        label: "Properties",
        controls: [
          { kind: "button", command: "table.name", size: "small", showLabel: true },
          { kind: "button", command: "table.resize", size: "small", showLabel: true }
        ]
      },
      {
        id: "tools",
        label: "Tools",
        controls: [{ kind: "button", command: "table.convert-to-range", size: "large" }]
      },
      {
        id: "style-options",
        label: "Table Style Options",
        controls: [
          {
            kind: "stack",
            controls: [
              { kind: "toggle", command: "table.header-row" },
              { kind: "toggle", command: "table.total-row" },
              { kind: "toggle", command: "table.banded-rows" }
            ]
          },
          {
            kind: "stack",
            controls: [
              { kind: "toggle", command: "table.first-column" },
              { kind: "toggle", command: "table.last-column" },
              { kind: "toggle", command: "table.banded-columns" }
            ]
          }
        ]
      },
      {
        id: "table-styles",
        label: "Table Styles",
        controls: [{ kind: "gallery", command: "table.style", items: tableStyleGalleryItems }]
      }
    ]
  };
}
var SLICER_COLUMN_OPTIONS = Array.from({ length: 10 }, (_v, i) => ({
  value: String(i + 1),
  label: String(i + 1)
})), SLICER_SIZE_CHOICES = SLICER_SIZE_OPTIONS.map((value) => ({ value, label: value }));
function slicerTab() {
  return {
    id: "slicer",
    label: "Slicer",
    contextual: (ctx) => !!activeSlicer(ctx),
    groups: [
      {
        id: "slicer",
        label: "Slicer",
        controls: [
          { kind: "button", command: "slicer.report-connections", size: "large" },
          { kind: "button", command: "slicer.settings", size: "large" }
        ]
      },
      {
        id: "slicer-styles",
        label: "Slicer Styles",
        controls: [{ kind: "gallery", command: "slicer.style", items: slicerStyleGalleryItems }]
      },
      {
        id: "buttons",
        label: "Buttons",
        controls: [
          {
            kind: "stack",
            controls: [
              {
                kind: "select",
                command: "slicer.columns",
                options: SLICER_COLUMN_OPTIONS,
                width: 56,
                editable: true,
                showLabel: true
              },
              {
                kind: "select",
                command: "slicer.button-height",
                options: SLICER_SIZE_CHOICES,
                width: 64,
                editable: true,
                showLabel: true
              }
            ]
          }
        ]
      },
      {
        id: "size",
        label: "Size",
        controls: [
          {
            kind: "stack",
            controls: [
              {
                kind: "select",
                command: "slicer.height",
                options: SLICER_SIZE_CHOICES,
                width: 64,
                editable: true,
                showLabel: true
              },
              {
                kind: "select",
                command: "slicer.width",
                options: SLICER_SIZE_CHOICES,
                width: 64,
                editable: true,
                showLabel: true
              }
            ]
          }
        ]
      },
      {
        id: "slicer-delete",
        label: "Delete",
        controls: [{ kind: "button", command: "slicer.delete", size: "large" }]
      }
    ]
  };
}
var TIMELINE_LEVEL_OPTIONS = [
  { value: "0", label: "Years" },
  { value: "1", label: "Quarters" },
  { value: "2", label: "Months" },
  { value: "3", label: "Days" }
];
function timelineTab() {
  return {
    id: "timeline",
    label: "Timeline",
    contextual: (ctx) => !!activeTimeline(ctx),
    groups: [
      {
        id: "timeline",
        label: "Timeline",
        controls: [
          { kind: "button", command: "timeline.settings", size: "large" },
          { kind: "button", command: "timeline.report-connections", size: "large" }
        ]
      },
      {
        id: "time-level",
        label: "Show",
        controls: [
          {
            kind: "select",
            command: "timeline.level",
            options: TIMELINE_LEVEL_OPTIONS,
            width: 96
          }
        ]
      },
      {
        id: "timeline-delete",
        label: "Delete",
        controls: [{ kind: "button", command: "timeline.delete", size: "large" }]
      }
    ]
  };
}
function withSmartArtKit(ctx, sections) {
  if (!activeSmartArt(ctx)) return [];
  let kit2 = loadedSmartArtKit();
  return kit2 ? sections(kit2) : (loadSmartArtKit().then(
    () => ctx.requestRender(),
    () => {
    }
  ), []);
}
function smartArtDesignTab() {
  let small = (key) => ({
    kind: "button",
    command: smartArtCommandId(key),
    showLabel: true
  });
  return {
    id: "smartart-design",
    label: "SmartArt Design",
    contextual: (ctx) => !!activeSmartArt(ctx),
    groups: [
      {
        id: "create-graphic",
        label: DIAGRAM_DESIGN_GROUPS.create,
        controls: [
          {
            kind: "menu",
            label: DIAGRAM_ADD_SHAPE_LABEL,
            icon: "xl-smartArtAddShape",
            size: "large",
            items: DIAGRAM_ADD_SHAPE_COMMANDS.map((command) => ({
              command: smartArtCommandId(command.key)
            }))
          },
          { kind: "toggle", command: smartArtCommandId("textPane"), size: "large" },
          { kind: "stack", controls: [small("promote"), small("demote")] },
          { kind: "stack", controls: [small("moveUp"), small("moveDown")] }
        ]
      },
      {
        id: "layouts",
        label: DIAGRAM_DESIGN_GROUPS.layouts,
        controls: [{ kind: "button", command: smartArtCommandId("changeLayout"), size: "large" }]
      },
      {
        id: "smartart-format",
        label: "SmartArt Styles",
        controls: [
          {
            kind: "gallery",
            command: "smartart.style",
            items: () => [],
            sections: (ctx) => withSmartArtKit(
              ctx,
              (kit2) => gallerySections(
                kit2.smartArtStylesGalleryState(
                  drawingSchemeColors(ctx.workbook()?.theme).accent1,
                  activeSmartArt(ctx)?.smartArt.quickStyleId,
                  (key) => ctx.t(key)
                ).sections
              )
            )
          },
          {
            kind: "gallery",
            command: "smartart.colors",
            items: () => [],
            sections: (ctx) => withSmartArtKit(
              ctx,
              (kit2) => gallerySections(
                kit2.smartArtColorsGalleryState(
                  drawingSchemeColors(ctx.workbook()?.theme),
                  activeSmartArt(ctx)?.smartArt.colorsId,
                  (key) => ctx.t(key)
                ).sections
              )
            )
          }
        ]
      }
    ]
  };
}
function withChartUiKit(pick) {
  return (ctx) => {
    if (!activeChart(ctx)) return [];
    let kit2 = loadedChartUiKit();
    return kit2 ? pick(kit2)(ctx) : (loadChartUiKit().then(
      () => ctx.requestRender(),
      () => {
      }
    ), []);
  };
}
function chartDesignTab() {
  return {
    id: "chart-design",
    label: "Chart Design",
    contextual: (ctx) => !!activeChart(ctx),
    groups: [
      {
        id: "chart-styles",
        label: "Chart Styles",
        controls: [
          {
            kind: "gallery",
            command: "chart.styles",
            items: withChartUiKit((kit2) => kit2.chartStyleGalleryItems),
            sections: withChartUiKit((kit2) => kit2.chartStyleGallerySections)
          },
          {
            kind: "gallery",
            command: "chart.colors",
            items: withChartUiKit((kit2) => kit2.chartColorGalleryItems),
            sections: withChartUiKit((kit2) => kit2.chartColorGallerySections)
          }
        ]
      },
      {
        id: "chart-layouts",
        label: "Chart Layouts",
        controls: [
          {
            kind: "split",
            command: "chart.add-element",
            size: "large",
            menu: [
              { command: "chart.title", label: "Chart Title" },
              { command: "chart.legend", label: "Legend" },
              { command: "chart.data-labels", label: "Data Labels" }
            ]
          },
          {
            kind: "gallery",
            command: "chart.quick-layout",
            items: withChartUiKit((kit2) => kit2.chartQuickLayoutGalleryItems),
            sections: withChartUiKit((kit2) => kit2.chartQuickLayoutGallerySections)
          },
          { kind: "button", command: "chart.title", size: "large" },
          { kind: "toggle", command: "chart.legend", size: "large" }
        ]
      },
      {
        id: "chart-data",
        label: "Data",
        controls: [
          { kind: "button", command: "chart.switch-row-column", size: "large" },
          { kind: "button", command: "chart.select-data", size: "large" },
          {
            kind: "split",
            command: "chart.pivot-field-buttons",
            showLabel: true,
            menu: PIVOT_CHART_FIELDS.map(({ command }) => ({ command }))
          }
        ]
      },
      {
        id: "type",
        label: "Type",
        controls: [
          {
            kind: "split",
            command: "chart.type",
            size: "large",
            menu: CHART_TYPES.map(([type, label]) => ({ command: "chart.type", arg: type, label }))
          }
        ]
      },
      {
        id: "series-options",
        label: "Series Options",
        controls: [
          { kind: "button", command: "chart.format-series", size: "large" },
          { kind: "button", command: "chart.format-area", size: "large" }
        ]
      },
      {
        id: "chart-delete",
        label: "Delete",
        controls: [{ kind: "button", command: "chart.delete", size: "large" }]
      }
    ]
  };
}
var sep = { separator: true }, items = (...ids) => ids.map((id) => id === "-" ? sep : { command: id }), SORT_FILTER_MENU = items(
  "data.sort-asc",
  "data.sort-desc",
  "data.sort-custom",
  "-",
  "data.filter",
  "data.filter-clear",
  "data.filter-reapply"
), AUTOSUM_MENU = [
  ...AUTOSUM_FUNCTIONS.map(([fn, label]) => ({
    command: fn === "SUM" ? "home.autosum" : `home.autosum-${fn.toLowerCase()}`,
    label
  })),
  sep,
  { command: "home.autosum-more" }
];
function homeStyleGroups() {
  return [
    {
      id: "styles",
      label: "Styles",
      controls: [
        {
          kind: "menu",
          label: "Conditional Formatting",
          icon: "xl-conditional",
          size: "large",
          items: [
            ...QUICK_RULES.map(([kind, label]) => ({
              command: "home.cf-quick",
              arg: kind,
              label
            })),
            sep,
            ...DATA_BAR_COLORS.map(([id, label]) => ({
              command: "home.cf-data-bar",
              arg: id,
              label
            })),
            sep,
            ...COLOR_SCALES.map(([id, label]) => ({
              command: "home.cf-color-scale",
              arg: id,
              label
            })),
            sep,
            ...ICON_SETS.map(([id, label]) => ({ command: "home.cf-icon-set", arg: id, label })),
            sep,
            ...items(
              "home.cf-new-rule",
              "home.cf-clear-selection",
              "home.cf-clear-sheet",
              "home.cf-manage"
            )
          ]
        },
        { kind: "gallery", command: "home.format-as-table", items: tableStyleGalleryItems },
        { kind: "gallery", command: "home.cell-styles", items: cellStyleGalleryItems }
      ]
    },
    {
      id: "cells",
      label: "Cells",
      controls: [
        {
          kind: "split",
          command: "cells.insert-split",
          size: "large",
          menu: items("cells.insert", "cells.insert-rows", "cells.insert-columns", "sheet.insert")
        },
        {
          kind: "split",
          command: "cells.delete-split",
          size: "large",
          menu: items("cells.delete", "cells.delete-rows", "cells.delete-columns", "sheet.delete")
        },
        {
          kind: "menu",
          label: "Format",
          icon: "xl-formatCells",
          size: "large",
          items: items(
            "format.row-height",
            "format.autofit-rows",
            "format.column-width",
            "format.autofit-columns",
            "format.default-width",
            "-",
            "format.hide-rows",
            "format.hide-columns",
            "sheet.hide",
            "format.unhide-rows",
            "format.unhide-columns",
            "sheet.unhide",
            "-",
            "sheet.rename",
            "sheet.move-copy",
            "sheet.tab-color",
            "-",
            "review.protect-sheet",
            "format.lock-cell",
            "format.cells"
          )
        }
      ]
    },
    {
      id: "editing",
      label: "Editing",
      controls: [
        {
          kind: "split",
          command: "home.autosum",
          size: "small",
          showLabel: true,
          menu: AUTOSUM_MENU
        },
        {
          kind: "menu",
          label: "Fill",
          icon: "xl-fillDown",
          size: "small",
          items: items(
            "home.fill-down",
            "home.fill-right",
            "home.fill-up",
            "home.fill-left",
            "-",
            "home.fill-series"
          )
        },
        {
          kind: "menu",
          label: "Clear",
          icon: "xl-clear",
          size: "small",
          items: items(
            "home.clear-all",
            "home.clear-formats",
            "home.clear-contents",
            "home.clear-comments",
            "home.clear-hyperlinks"
          )
        },
        {
          kind: "menu",
          label: "Sort & Filter",
          icon: "xl-sortFilter",
          size: "large",
          items: SORT_FILTER_MENU
        },
        {
          kind: "menu",
          label: "Find & Select",
          icon: "xl-findSelect",
          size: "large",
          items: items(
            "home.find",
            "home.replace",
            "home.go-to",
            "home.go-to-special",
            "-",
            "home.select-formulas",
            "home.select-comments",
            "home.select-conditional",
            "home.select-constants",
            "home.select-validation"
          )
        }
      ]
    }
  ];
}

// src/xlsx/ribbon/tabs/home.ts
function homeTab() {
  return {
    id: "home",
    label: "Home",
    groups: [
      {
        id: "clipboard",
        label: "Clipboard",
        controls: [
          {
            kind: "split",
            command: "home.paste",
            size: "large",
            menu: items(
              "home.paste",
              "home.paste-values",
              "home.paste-formulas",
              "home.paste-formatting",
              "home.paste-transpose",
              "-",
              "home.paste-special"
            )
          },
          {
            kind: "stack",
            controls: [
              { kind: "button", command: "home.cut", showLabel: true },
              { kind: "button", command: "home.copy", showLabel: true },
              { kind: "toggle", command: "home.format-painter", showLabel: true }
            ]
          }
        ]
      },
      {
        id: "font",
        label: "Font",
        launcher: "home.font-settings",
        controls: [
          {
            kind: "select",
            command: "home.font-name",
            options: FONT_NAMES.map((n) => ({ value: n, label: n })),
            width: 130,
            editable: true
          },
          {
            kind: "select",
            command: "home.font-size",
            options: FONT_SIZES.map((n) => ({ value: String(n), label: String(n) })),
            width: 52,
            editable: true
          },
          { kind: "button", command: "home.grow-font", size: "small" },
          { kind: "button", command: "home.shrink-font", size: "small" },
          { kind: "separator" },
          { kind: "toggle", command: "home.bold", size: "small" },
          { kind: "toggle", command: "home.italic", size: "small" },
          {
            kind: "split",
            command: "home.underline",
            size: "small",
            menu: items("home.underline", "home.underline-double")
          },
          { kind: "toggle", command: "home.strikethrough", size: "small" },
          {
            kind: "split",
            command: "home.borders",
            size: "small",
            menu: [
              ...BORDER_PRESETS.map(([preset, label, glyph]) => ({
                command: "home.borders",
                arg: preset,
                label,
                icon: icon(glyph)
              })),
              sep,
              { command: "home.borders-more" }
            ]
          },
          { kind: "color", command: "home.fill-color", label: "Fill Color", icon: "xl-fillColor" },
          { kind: "color", command: "home.font-color", label: "Font Color", icon: "xl-fontColor" }
        ]
      },
      {
        id: "alignment",
        label: "Alignment",
        launcher: "home.alignment-settings",
        controls: [
          { kind: "toggle", command: "home.align-top", size: "small" },
          { kind: "toggle", command: "home.align-middle", size: "small" },
          { kind: "toggle", command: "home.align-bottom", size: "small" },
          {
            kind: "menu",
            label: "Orientation",
            icon: "xl-orientation",
            size: "small",
            items: [
              ...ORIENTATIONS.map(([deg, label]) => ({
                command: "home.orientation",
                arg: deg,
                label
              })),
              sep,
              { command: "home.alignment-settings" }
            ]
          },
          { kind: "toggle", command: "home.wrap-text", size: "small", showLabel: true },
          { kind: "separator" },
          { kind: "toggle", command: "home.align-left", size: "small" },
          { kind: "toggle", command: "home.align-center", size: "small" },
          { kind: "toggle", command: "home.align-right", size: "small" },
          { kind: "button", command: "home.indent-decrease", size: "small" },
          { kind: "button", command: "home.indent-increase", size: "small" },
          {
            kind: "split",
            command: "home.merge-center",
            size: "small",
            showLabel: true,
            menu: items(
              "home.merge-center",
              "home.merge-across",
              "home.merge-cells",
              "home.unmerge"
            )
          }
        ]
      },
      {
        id: "number",
        label: "Number",
        launcher: "home.number-settings",
        controls: [
          {
            kind: "select",
            command: "home.number-format",
            options: numberFormatOptions,
            width: 120
          },
          {
            kind: "split",
            command: "home.accounting",
            size: "small",
            menu: [
              ...ACCOUNTING_FORMATS.map(([id, label]) => ({
                command: "home.accounting",
                arg: id,
                label
              })),
              sep,
              { command: "home.accounting-more" }
            ]
          },
          { kind: "button", command: "home.percent", size: "small" },
          { kind: "button", command: "home.comma", size: "small" },
          { kind: "button", command: "home.decimal-increase", size: "small" },
          { kind: "button", command: "home.decimal-decrease", size: "small" }
        ]
      },
      ...homeStyleGroups(),
      {
        id: "add-ins",
        label: "Add-ins",
        controls: [{ kind: "button", command: "home.add-ins", size: "large" }]
      }
    ]
  };
}

// src/xlsx/ribbon/tabs/formulas-data.ts
var fnItems = (category) => [
  ...functionsIn(category).map((f) => ({
    command: "formulas.function",
    arg: f.name,
    label: f.name
  })),
  { separator: true },
  { command: "formulas.insert-function" }
];
function formulasTab() {
  return {
    id: "formulas",
    label: "Formulas",
    groups: [
      {
        id: "function-library",
        label: "Function Library",
        controls: [
          { kind: "button", command: "formulas.insert-function", size: "large" },
          { kind: "split", command: "home.autosum", size: "large", menu: AUTOSUM_MENU },
          { kind: "button", command: "formulas.recent", size: "large" },
          ...FUNCTION_MENUS.map(([label, category, glyph]) => ({
            kind: "menu",
            label,
            icon: `xl-${glyph}`,
            size: "large",
            items: fnItems(category)
          })),
          {
            kind: "menu",
            label: "More Functions",
            icon: "xl-moreFunctions",
            size: "large",
            items: MORE_FUNCTION_CATEGORIES.flatMap((category) => [
              ...functionsIn(category).map((f) => ({
                command: "formulas.function",
                arg: f.name,
                label: f.name
              })),
              { separator: true }
            ]).concat([{ command: "formulas.insert-function" }])
          }
        ]
      },
      {
        id: "defined-names",
        label: "Defined Names",
        controls: [
          { kind: "button", command: "formulas.name-manager", size: "large" },
          {
            kind: "stack",
            controls: [
              { kind: "button", command: "formulas.define-name", showLabel: true },
              { kind: "button", command: "formulas.use-in-formula", showLabel: true },
              { kind: "button", command: "formulas.create-from-selection", showLabel: true }
            ]
          }
        ]
      },
      {
        id: "formula-auditing",
        label: "Formula Auditing",
        controls: [
          {
            kind: "stack",
            controls: [
              { kind: "button", command: "formulas.trace-precedents", showLabel: true },
              { kind: "button", command: "formulas.trace-dependents", showLabel: true },
              {
                kind: "split",
                command: "formulas.remove-arrows",
                showLabel: true,
                menu: [
                  { command: "formulas.remove-arrows" },
                  { command: "formulas.remove-precedent-arrows" },
                  { command: "formulas.remove-dependent-arrows" }
                ]
              }
            ]
          },
          {
            kind: "stack",
            controls: [
              { kind: "toggle", command: "formulas.show-formulas", showLabel: true },
              { kind: "button", command: "formulas.error-checking", showLabel: true },
              { kind: "button", command: "formulas.evaluate-formula", showLabel: true }
            ]
          },
          { kind: "toggle", command: "formulas.watch-window", size: "large" }
        ]
      },
      {
        id: "calculation",
        label: "Calculation",
        controls: [
          {
            kind: "menu",
            label: "Calculation Options",
            icon: "xl-calculator",
            size: "large",
            items: [{ command: "formulas.calc-automatic" }, { command: "formulas.calc-manual" }]
          },
          {
            kind: "stack",
            controls: [
              { kind: "button", command: "formulas.calculate-now", showLabel: true },
              { kind: "button", command: "formulas.calculate-sheet", showLabel: true }
            ]
          }
        ]
      }
    ]
  };
}
function dataTab() {
  return {
    id: "data",
    label: "Data",
    groups: [
      {
        id: "get-transform",
        label: "Get & Transform Data",
        controls: [
          {
            kind: "menu",
            label: "Get Data",
            icon: "xl-getData",
            size: "large",
            items: [
              { command: "data.get-data-text" },
              { command: "data.get-data-workbook" },
              { command: "data.get-data-web" },
              { command: "data.get-data-database" },
              { command: "data.get-data-other" }
            ]
          }
        ]
      },
      {
        id: "queries-connections",
        label: "Queries & Connections",
        controls: [
          { kind: "button", command: "data.refresh-all", size: "large" },
          {
            kind: "stack",
            controls: [
              { kind: "button", command: "data.queries-connections", showLabel: true },
              { kind: "button", command: "data.edit-links", showLabel: true }
            ]
          }
        ]
      },
      {
        id: "sort-filter",
        label: "Sort & Filter",
        controls: [
          {
            kind: "stack",
            controls: [
              { kind: "button", command: "data.sort-asc" },
              { kind: "button", command: "data.sort-desc" }
            ]
          },
          { kind: "button", command: "data.sort-custom", size: "large" },
          { kind: "toggle", command: "data.filter", size: "large" },
          {
            kind: "stack",
            controls: [
              { kind: "button", command: "data.filter-clear", showLabel: true },
              { kind: "button", command: "data.filter-reapply", showLabel: true },
              { kind: "button", command: "data.advanced-filter", showLabel: true }
            ]
          }
        ]
      },
      {
        id: "data-tools",
        label: "Data Tools",
        controls: [
          { kind: "button", command: "data.text-to-columns", size: "large" },
          { kind: "button", command: "data.flash-fill", size: "large" },
          { kind: "button", command: "data.remove-duplicates", size: "large" },
          { kind: "button", command: "data.validation", size: "large" },
          { kind: "button", command: "data.consolidate", size: "large" }
        ]
      },
      {
        id: "forecast",
        label: "Forecast",
        controls: [
          {
            kind: "menu",
            label: "What-If Analysis",
            icon: "xl-whatIf",
            size: "large",
            items: [
              { command: "data.scenario-manager" },
              { command: "data.goal-seek" },
              { command: "data.data-table" }
            ]
          },
          { kind: "button", command: "data.forecast-sheet", size: "large" }
        ]
      },
      {
        id: "outline",
        label: "Outline",
        controls: [
          { kind: "button", command: "data.group", size: "large" },
          { kind: "button", command: "data.ungroup", size: "large" },
          { kind: "button", command: "data.subtotal", size: "large" }
        ]
      }
    ]
  };
}
var states = /* @__PURE__ */ new WeakMap();
function drawState(ctx) {
  let state = states.get(ctx);
  if (!state) {
    let created = new DrawState();
    created.onChange(() => {
      syncInkTool(ctx, created), ctx.requestRender();
    }), states.set(ctx, created), state = created;
  }
  return state;
}
function syncInkTool(ctx, state) {
  let tool2 = state.canvasTool, ink = ctx.grid()?.ink?.();
  ink?.setRuler?.(state.snapshot.ruler), ink?.setTool(
    tool2 ? { tool: tool2, color: state.pen.color, width: state.pen.width, touch: state.snapshot.touch } : void 0
  );
}
var hasInk = (ctx) => !!ctx.workbook()?.sheets[ctx.activeSheet()]?.drawings.some((drawing) => drawing.kind === "ink"), TOOL_DESCRIPTIONS = {
  select: "Select objects and text instead of drawing.",
  lasso: "Draw around ink to select it.",
  eraser: "Erase the ink strokes you touch."
};
function tool(id, label, glyph, value) {
  let command = {
    id,
    label,
    description: TOOL_DESCRIPTIONS[value],
    icon: icon(glyph),
    lock: "objects",
    unavailable: "An editable sheet that allows objects is required.",
    checked: (ctx) => drawState(ctx).snapshot.tool === value,
    run: (ctx) => drawState(ctx).setTool(value)
  };
  return value === "select" ? viewing(command) : editing(command);
}
function drawCommands() {
  return [
    tool("draw.select", "Select", "drawSelect", "select"),
    tool("draw.lasso", "Lasso Select", "lasso", "lasso"),
    tool("draw.eraser", "Eraser", "eraser", "eraser"),
    editing({
      id: "draw.pens",
      label: "Pens",
      icon: icon("penColor"),
      lock: "objects",
      unavailable: "An editable sheet that allows objects is required.",
      run: (ctx, arg) => {
        let [kind, index] = String(arg).split(":"), at = Number(index);
        Number.isInteger(at) && (kind === "remove" ? drawState(ctx).removePen(at) : drawState(ctx).selectPen(at));
      }
    }),
    editing({
      id: "draw.add-pen",
      label: "Add Pen",
      icon: icon("addPen"),
      lock: "objects",
      unavailable: (ctx) => drawState(ctx).snapshot.pens.length >= 12 ? "The pen gallery is full." : "An editable sheet that allows objects is required.",
      enabled: (ctx) => drawState(ctx).snapshot.pens.length < 12,
      run: (ctx, arg) => {
        let kind = ["pen", "pencil", "highlighter"].find((item) => item === arg);
        drawState(ctx).addPen(kind ?? "pen");
      }
    }),
    editing({
      id: "draw.pen",
      label: "Pens",
      lock: "objects",
      unavailable: "An editable sheet that allows objects is required.",
      run: (ctx, arg) => {
        let change = arg;
        change && drawState(ctx).updatePen(change);
      }
    }),
    editing({
      id: "draw.ruler",
      label: "Ruler",
      description: "Show the ruler and draw straight lines along its edge.",
      icon: icon("ruler"),
      lock: "objects",
      unavailable: "An editable sheet that allows objects is required.",
      checked: (ctx) => drawState(ctx).snapshot.ruler,
      run: (ctx) => {
        let state = drawState(ctx);
        state.setRuler(!state.snapshot.ruler);
      }
    }),
    editing({
      id: "draw.touch",
      description: "Draw with your finger as well as a pen or mouse.",
      label: "Draw with Touch",
      icon: icon("drawTouch"),
      lock: "objects",
      unavailable: "An editable sheet that allows objects is required.",
      checked: (ctx) => drawState(ctx).snapshot.touch,
      run: (ctx) => {
        let state = drawState(ctx);
        state.setTouch(!state.snapshot.touch);
      }
    }),
    editing({
      id: "draw.ink-to-shape",
      description: "Turn ink you drew into a shape.",
      label: "Ink to Shape",
      icon: icon("inkToShape"),
      lock: "objects",
      unavailable: "Select ink with Lasso Select or select an ink drawing.",
      enabled: (ctx) => ctx.grid()?.ink?.().hasSelection() ?? false,
      run: async (ctx) => {
        await ctx.grid()?.ink?.().inkToShape() === false && ctx.toast(ctx.t("Ink to Shape did not recognize a shape in the selected ink."), "info");
      }
    }),
    editing({
      id: "draw.ink-to-math",
      description: "Turn handwritten math into an equation.",
      label: "Ink to Math",
      icon: icon("inkToMath"),
      lock: "objects",
      unavailable: () => inkMathRecognizer() ? "An editable sheet that allows objects is required." : "Ink to Math needs a handwriting recognizer, which this editor does not include.",
      enabled: () => !!inkMathRecognizer(),
      run: async (ctx) => {
        let recognizer = inkMathRecognizer();
        if (!recognizer) return;
        let { openInkEquation } = await import('./equation-7ZD4R37B.js');
        await openInkEquation(ctx, recognizer);
      }
    }),
    viewing({
      id: "draw.replay",
      description: "Watch the ink being drawn again, in the order it was drawn.",
      label: "Ink Replay",
      icon: icon("inkReplay"),
      unavailable: "There is no ink on this sheet to replay.",
      enabled: (ctx) => hasInk(ctx) || (ctx.grid()?.ink?.().replaying() ?? false),
      checked: (ctx) => ctx.grid()?.ink?.().replaying() ?? false,
      run: (ctx) => {
        drawState(ctx).setTool("select"), ctx.grid()?.ink?.().replay();
      }
    })
  ];
}
function renderPenStrip(ctx, update2) {
  let doc = ctx.root.ownerDocument, strip = doc.createElement("office-ui-ink-pens");
  strip.addEventListener("office-ink-pen-select", (event) => {
    ctx.commands.run(
      "draw.pens",
      `pen:${event.detail.index}`
    );
  }), strip.addEventListener("office-ink-pen-remove", (event) => {
    ctx.commands.run(
      "draw.pens",
      `remove:${event.detail.index}`
    );
  }), strip.addEventListener("office-ink-pen-change", (event) => {
    let { color, width } = event.detail;
    ctx.commands.run("draw.pen", { ...color ? { color } : {}, ...width ? { width } : {} });
  });
  let defined = false, define = () => {
    let ribbon = strip.closest("office-ui-ribbon");
    defined || !strip.isConnected || ribbon?.selected !== "draw" || (defined = true, shown3?.disconnect(), registerInkElements(doc.defaultView?.customElements));
  }, Observer = doc.defaultView?.IntersectionObserver, shown3 = Observer ? new Observer(define) : void 0;
  return shown3?.observe(strip), update2(() => {
    define();
    let snapshot = drawState(ctx).snapshot, command = ctx.commands.get("draw.pens"), enabled = ctx.commands.isEnabled("draw.pens");
    strip.labels = inkPensLabels((text3) => ctx.t(text3), ctx.locale()), strip.pens = snapshot.pens, strip.selected = snapshot.tool === "pen" ? snapshot.pen : -1, strip.disabled = !enabled, strip.disabledReason = !enabled && command ? unavailableReason(ctx, command) ?? "" : "";
  }), strip;
}

// src/xlsx/ribbon/tabs/draw.ts
function drawTab() {
  return {
    id: "draw",
    label: "Draw",
    groups: [
      {
        id: "drawing-tools",
        label: "Drawing Tools",
        controls: [
          { kind: "toggle", command: "draw.select", size: "large" },
          { kind: "toggle", command: "draw.lasso", size: "large" },
          { kind: "toggle", command: "draw.eraser", size: "large" },
          { kind: "element", command: "draw.pens", render: renderPenStrip },
          {
            kind: "menu",
            label: "Add Pen",
            icon: "xl-addPen",
            size: "large",
            items: [
              { command: "draw.add-pen", arg: "pen", label: "Pen" },
              { command: "draw.add-pen", arg: "pencil", label: "Pencil" },
              { command: "draw.add-pen", arg: "highlighter", label: "Highlighter" }
            ]
          },
          { kind: "toggle", command: "draw.touch", size: "large" }
        ]
      },
      {
        id: "stencils",
        label: "Stencils",
        controls: [{ kind: "toggle", command: "draw.ruler", size: "large" }]
      },
      {
        id: "convert",
        label: "Convert",
        controls: [
          { kind: "button", command: "draw.ink-to-shape", size: "large" },
          { kind: "button", command: "draw.ink-to-math", size: "large" }
        ]
      },
      {
        id: "replay",
        label: "Replay",
        controls: [{ kind: "toggle", command: "draw.replay", size: "large" }]
      }
    ]
  };
}
var picked = /* @__PURE__ */ new WeakMap(), englishKey = (fallback) => fallback.replace(/\{\{(\w+)\}\}/gu, "{$1}");
function selected(ctx) {
  let found = activeChart(ctx), book = ctx.workbook();
  if (!found || !book || found.chart.editBlocked) return;
  let kit2 = loadedXlsxChartKit();
  if (kit2)
    return { ...found, space: kit2.chartSpaceOf(book, found.chart), sheet: ctx.activeSheet() };
}
function chartElementOptions(ctx) {
  let chart = selected(ctx);
  if (!chart) return [];
  let translate2 = (key, params, fallback) => ctx.t(englishKey(fallback ?? key), params);
  return chartSpaceTargetOptions(chart.space).filter((option) => option.target.kind !== "title" || chart.chart.title).map((option) => ({
    value: option.key,
    label: translateChartFormatText(option.label, translate2)
  }));
}
function chartFormatTarget(ctx) {
  let chart = selected(ctx);
  if (!chart) return;
  let memo = picked.get(ctx), keys = chartElementOptions(ctx).map((option) => option.value), key = memo && memo.sheet === chart.sheet && memo.index === chart.index && keys.includes(memo.key) ? memo.key : "chartArea", target52 = parseChartFormatTargetKey(key);
  return target52 && { ...chart, key, target: target52 };
}
var reason = "Select an editable chart.", chartFormatActions = {
  "chart.format-selection": "Format Selection",
  "chart.reset-style": "Reset to Match Style",
  "chart.shape-style": "Shape Styles",
  "chart.shape-fill": "Shape Fill",
  "chart.shape-outline": "Shape Outline",
  "chart.shape-effects": "Shape Effects",
  "chart.word-art-style": "WordArt Styles",
  "chart.text-fill": "Text Fill",
  "chart.text-outline": "Text Outline",
  "chart.size": "Size"
}, chartFormatIcons = {
  "chart.format-selection": "xl-formatCells",
  "chart.reset-style": "reset",
  "chart.shape-style": "quickStyles",
  "chart.shape-fill": "xl-fillColor",
  "chart.shape-outline": "line",
  "chart.shape-effects": "effects",
  "chart.word-art-style": "insertWordArt",
  "chart.text-fill": "xl-fontColor",
  "chart.text-outline": "xl-fontColor",
  "chart.size": "fullscreen"
};
function chartFormatTabCommands() {
  return [
    editing({
      id: "chart.element",
      label: "Chart Elements",
      unavailable: reason,
      lock: "objects",
      enabled: (ctx) => !!chartFormatTarget(ctx),
      value: (ctx) => chartFormatTarget(ctx)?.key ?? "chartArea",
      run: (ctx, arg) => {
        let chart = chartFormatTarget(ctx);
        if (!chart || typeof arg != "string" || !parseChartFormatTargetKey(arg)) return;
        let key = chartFormatTargetKey(parseChartFormatTargetKey(arg));
        picked.set(ctx, { sheet: chart.sheet, index: chart.index, key }), ctx.requestRender();
      }
    }),
    ...Object.entries(chartFormatActions).map(
      ([id, label]) => editing({
        id,
        label,
        ...chartFormatIcons[id] ? { icon: chartFormatIcons[id] } : {},
        unavailable: reason,
        lock: "objects",
        enabled: (ctx) => !!chartFormatTarget(ctx),
        run: async (ctx, arg) => {
          let chart = chartFormatTarget(ctx);
          if (!chart) return;
          let { runChartFormat } = await import('./chart-format-tab-actions-5ODLHHBN.js');
          await runChartFormat(ctx, chart, id, arg, chartFormatTarget);
        }
      })
    )
  ];
}

// src/ribbon/shape-thumbnail-path.ts
var SHAPE_THUMB_VIEW_BOX = "-1 -1 20 20", paths = /* @__PURE__ */ new Map();
function shapeThumbnailPathWith(evaluate, preset) {
  let cached = paths.get(preset);
  if (cached !== void 0) return cached;
  let path = evaluate(preset, 18, 18)?.svgPath ?? "";
  return paths.set(preset, path), path;
}

// src/xlsx/commands/insert-shapes.ts
var presets = new Map(
  SHAPE_PALETTE.flatMap((group) => group.shapes.map((shape2) => [shape2.preset, shape2.name]))
), shapeNames = {
  en: enShapes,
  fr: frShapes,
  de: deShapes,
  es: esShapes,
  zh: zhShapes
}, translateShape = (ctx, name) => shapeNames[ctx.locale().split("-")[0] ?? "en"]?.[name] ?? name;
function buildSections(names, kit2) {
  return SHAPE_PALETTE.map((group) => ({
    title: names[group.name] ?? group.name,
    columns: 8,
    tileWidth: 26,
    tileHeight: 26,
    items: group.shapes.map(({ preset: id, name }) => ({
      id,
      label: names[name] ?? name,
      ...kit2 ? {
        preview: `<svg xmlns="http://www.w3.org/2000/svg" width="22" height="22" viewBox="${SHAPE_THUMB_VIEW_BOX}"><path d="${shapeThumbnailPathWith(kit2.evaluatePresetShape, id)}" fill="none" stroke="currentColor"/></svg>`
      } : {}
    }))
  }));
}
var sectionsByLanguage = /* @__PURE__ */ new Map();
function shapeSections(ctx) {
  let names = shapeNames[ctx.locale().split("-")[0] ?? "en"] ?? enShapes, kit2 = currentXlsxGeometryKit();
  if (!kit2) return buildSections(names, void 0);
  let saved = sectionsByLanguage.get(names);
  if (saved) return saved;
  let sections = buildSections(names, kit2);
  return sectionsByLanguage.set(names, sections), sections;
}
var loadShapeSections = () => loadXlsxGeometryEngine(), shapeGallery = (command = "insert.shapes") => ({
  kind: "gallery",
  command,
  items: () => [],
  sections: shapeSections,
  loadSections: loadShapeSections
});
function textBox(ctx, edit) {
  let t = target(ctx);
  if (!t) return;
  let index = edit ? ctx.selection.get().drawing : void 0, drawing = index === void 0 ? void 0 : t.ws.drawings[index], shape2 = drawing?.kind === "unsupported" ? drawing.shape : void 0;
  if (edit && (!shape2?.textBox || shape2.wordArt || shape2.equationParagraphs)) return;
  let input = textArea(ctx, shape2?.text?.text ?? "", 4);
  return showDialog(ctx, {
    name: "text-box",
    heading: edit ? "Edit Text Box" : "Text Box",
    body: field(ctx, "Text", input),
    opened: () => input.select(),
    submit: () => {
      let live = target(ctx), command = edit ? "drawing.edit-text-box" : "insert.text-box";
      if (live?.session !== t.session || live.ws !== t.ws || !ctx.commands.isEnabled(command))
        return false;
      if (index !== void 0) {
        if (t.ws.drawings[index] !== drawing) return false;
        t.session.setTextBoxText(live.sheet, index, input.value);
      } else {
        let added = t.session.addShape(live.sheet, pictureAnchorAt(t.active, 180, 80), {
          kind: "textBox",
          name: ctx.t("Text Box"),
          text: input.value
        });
        ctx.selection.set({ drawing: added });
      }
      return true;
    }
  });
}
function insertShapeCommands() {
  return [
    editing({
      id: "insert.shapes",
      label: "Shapes",
      icon: icon("shapes"),
      lock: "objects",
      run: (ctx, arg) => {
        let name = typeof arg == "string" ? presets.get(arg) : void 0;
        if (!name || typeof arg != "string") return;
        let insert = () => {
          let t = target(ctx);
          if (!t) return;
          let size = 100, index = t.session.addShape(t.sheet, pictureAnchorAt(t.active, size, size * 0.7), {
            kind: "preset",
            preset: arg,
            name: translateShape(ctx, name)
          });
          ctx.selection.set({ drawing: index });
        };
        return loadedXlsxGeometryKit() ? insert() : loadXlsxGeometryEngine().then(insert);
      }
    }),
    ...[false, true].map(
      (edit) => editing({
        id: edit ? "drawing.edit-equation" : "insert.equation",
        label: edit ? "Edit Equation" : "Equation",
        icon: icon("equation"),
        lock: "objects",
        unavailable: edit ? "Select an editable equation text box on an editable sheet." : "An editable sheet that allows objects is required.",
        enabled: (ctx) => {
          if (!edit) return true;
          let index = ctx.selection.get().drawing, drawing = index === void 0 ? void 0 : target(ctx)?.ws.drawings[index];
          return drawing?.kind === "unsupported" && !!drawing.shape && shapeEquationTargets(drawing.shape, ctx.selection.get().groupChild).some(
            ({ equation, shape: shape2 }) => shape2.textBox && equation.omml
          );
        },
        run: async (ctx) => {
          let before = target(ctx), selected2 = ctx.selection.get().drawing, { openEquation } = await import('./equation-7ZD4R37B.js'), live = target(ctx);
          live?.ws !== before?.ws || live?.session !== before?.session || edit && selected2 !== ctx.selection.get().drawing || ctx.commands.isEnabled(edit ? "drawing.edit-equation" : "insert.equation") && await openEquation(ctx, edit);
        }
      })
    ),
    ...[false, true].map(
      (edit) => editing({
        id: edit ? "drawing.edit-text-box" : "insert.text-box",
        label: edit ? "Edit Text Box" : "Text Box",
        icon: icon("textBox"),
        lock: "objects",
        run: async (ctx) => {
          await textBox(ctx, edit);
        }
      })
    )
  ];
}
var panes = /* @__PURE__ */ new WeakMap();
function toggleSelectionPane(ctx) {
  panes.get(ctx)?.();
}
function drawingName(ctx, drawing, index) {
  return (drawing.kind === "unsupported" ? drawing.shape?.name : drawing.name) || ctx.t("Object {number}", { number: index + 1 });
}
function groupItems(ctx, shape2, parent = []) {
  return (shape2.children ?? []).map((child, index) => {
    let path = [...parent, index];
    return {
      name: child.name || ctx.t("Object {number}", { number: index + 1 }),
      path,
      children: groupItems(ctx, child, path)
    };
  });
}
function createSelectionPane(ctx) {
  let doc = ctx.host.ownerDocument, {
    element,
    heading: heading2,
    close,
    list,
    hide: dismiss
  } = selectionPaneFrame(doc, () => ctx.grid()?.focus());
  element.className = "xve-selection-pane", close.className = "xve-icon-button";
  let childList = (items2, drawing, parentName, level = 2) => {
    let nested = doc.createElement("ul");
    nested.className = "xve-selection-group", nested.setAttribute("role", "group"), nested.setAttribute("aria-label", parentName);
    let picked2 = selectedGroupChild(ctx), chosen = picked2?.drawing === drawing ? picked2.path.join(".") : void 0;
    for (let item of [...items2].reverse()) {
      let li = doc.createElement("li");
      li.setAttribute("aria-level", String(level));
      let button5 = doc.createElement("button");
      button5.type = "button", button5.dataset.drawingIndex = String(drawing), button5.dataset.groupPath = item.path.join("."), button5.textContent = item.name, button5.setAttribute("aria-pressed", String(item.path.join(".") === chosen)), button5.addEventListener("click", () => {
        target(ctx)?.ws.drawings[drawing] && (selectDrawing(ctx, drawing, false), selectGroupChild(ctx, drawing, item.path));
      }), li.append(button5), item.children.length && li.append(childList(item.children, drawing, item.name, level + 1)), nested.append(li);
    }
    return nested;
  }, lastSignature = "", refresh = () => {
    if (element.hidden) return;
    let t = target(ctx);
    if (!t) {
      element.hidden = true;
      return;
    }
    let title = ctx.t("Selection Pane");
    heading2.textContent = title, element.setAttribute("aria-label", title), close.setAttribute("aria-label", ctx.t("Close"));
    let entries = t.ws.drawings.map((drawing, index) => ({
      name: drawingName(ctx, drawing, index),
      hideable: canHideDrawing(drawing),
      hidden: drawingHidden(drawing),
      items: drawing.kind === "unsupported" && drawing.shape?.kind === "group" ? groupItems(ctx, drawing.shape) : []
    })), canEdit = !ctx.readOnly() && !sheetLocked(ctx, "objects"), selected2 = selectedDrawings(ctx), child = selectedGroupChild(ctx)?.path.join("."), signature = JSON.stringify([t.sheet, entries, selected2, child, ctx.locale(), canEdit]);
    if (signature === lastSignature) return;
    lastSignature = signature;
    let focused = ctx.root.activeElement, active2 = focused instanceof HTMLButtonElement ? focused.dataset.drawingIndex : void 0, activePath = focused instanceof HTMLButtonElement ? focused.dataset.groupPath : void 0;
    if (list.replaceChildren(
      ...entries.map(({ name, hideable, hidden, items: items2 }, index) => {
        let row2 = doc.createElement("li"), button5 = doc.createElement("button");
        if (button5.type = "button", button5.dataset.drawingIndex = String(index), button5.textContent = name, button5.setAttribute("aria-pressed", String(selected2.includes(index))), button5.addEventListener("click", (event) => {
          let drawing = target(ctx)?.ws.drawings[index];
          drawing && (selectDrawing(ctx, index, event.ctrlKey || event.shiftKey || event.metaKey), ctx.grid()?.scrollTo(drawing.anchor.from));
        }), row2.append(button5), hideable) {
          let visibility = doc.createElement("button");
          visibility.className = "xve-selection-visibility", visibility.type = "button", visibility.disabled = !canEdit;
          let action = ctx.t(hidden ? "Show Drawing" : "Hide Drawing");
          visibility.title = action, visibility.setAttribute("aria-label", action + ": " + name), visibility.dataset.drawingIndex = String(index), visibility.dataset.visibility = "", visibility.textContent = hidden ? "\u25CB" : "\u25CF", visibility.addEventListener("click", () => {
            let live = target(ctx), drawing = live?.ws.drawings[index];
            !live || !drawing || ctx.readOnly() || sheetLocked(ctx, "objects") || (live.session.setDrawingHidden(live.sheet, index, !drawingHidden(drawing)), refresh());
          }), row2.append(visibility);
        }
        return items2.length && row2.append(childList(items2, index, name)), row2;
      }).reverse()
    ), active2 !== void 0) {
      let kind = activePath !== void 0 ? `[data-group-path="${activePath}"]` : focused instanceof HTMLButtonElement && focused.hasAttribute("data-visibility") ? "[data-visibility]" : ":not([data-visibility]):not([data-group-path])";
      list.querySelector(`[data-drawing-index="${active2}"]${kind}`)?.focus();
    }
  };
  return panes.set(ctx, () => {
    if (!element.hidden) {
      dismiss();
      return;
    }
    element.hidden = false, refresh(), close.focus();
  }), { element, refresh };
}

// src/xlsx/commands/arrange.ts
var ALIGNMENTS = [
  ["left", "Align Left"],
  ["center", "Align Center"],
  ["right", "Align Right"],
  ["top", "Align Top"],
  ["middle", "Align Middle"],
  ["bottom", "Align Bottom"]
], primary2 = (ctx) => selectedDrawings(ctx).at(-1), locked = "objects", hasTransformableSelection = (ctx) => {
  let sheet = target(ctx)?.ws, selected2 = selectedDrawings(ctx);
  return selected2.length > 0 && selected2.every((index) => canRotateDrawing(sheet?.drawings[index]));
}, SHARED_CHART = "Charts and pictures cannot be grouped or ungrouped while the workbook is shared.", sharedChart = (ctx, selected2) => {
  if (!ctx.collaborationActive?.()) return false;
  let sheet = target(ctx)?.ws;
  return selected2.some((index) => drawingHasSharedMember(sheet?.drawings[index]));
}, ROTATE_UNAVAILABLE = "Select pictures, shapes or groups to rotate or flip. Charts, SmartArt and form controls cannot be rotated.";
function arrangeCommands() {
  return [
    ...[
      [1, "forward", "Bring Forward"],
      [-1, "backward", "Send Backward"]
    ].map(
      ([direction, id, label]) => editing({
        id: "arrange." + id,
        label,
        icon: icon(direction === 1 ? "bringForward" : "sendBackward"),
        unavailable: "Select one object with another object in that direction.",
        lock: locked,
        enabled: (ctx) => {
          let t = target(ctx), child = selectedGroupChild(ctx);
          if (child)
            return canReorderGroupChild(t?.ws.drawings[child.drawing], child.path, direction);
          let index = primary2(ctx);
          return index !== void 0 && selectedDrawings(ctx).length === 1 && !!t?.ws.drawings[index + direction];
        },
        run: (ctx) => {
          let t = target(ctx), child = selectedGroupChild(ctx);
          if (t && child) {
            selectGroupChild(
              ctx,
              child.drawing,
              t.session.reorderGroupChild(t.sheet, child.drawing, child.path, direction)
            );
            return;
          }
          let index = primary2(ctx);
          t && index !== void 0 && setDrawingSelection(ctx, [t.session.reorderDrawing(t.sheet, index, direction)]);
        }
      })
    ),
    viewing({
      id: "arrange.selection-pane",
      label: "Selection Pane",
      icon: icon("selectionPane"),
      run: (ctx) => toggleSelectionPane(ctx)
    }),
    ...ALIGNMENTS.map(
      ([alignment, label]) => editing({
        id: "arrange.align-" + alignment,
        label,
        lock: locked,
        unavailable: "Select at least two objects to align.",
        enabled: (ctx) => {
          let sheet = target(ctx)?.ws;
          return selectedDrawings(ctx).filter((index) => {
            let drawing = sheet?.drawings[index];
            return drawing && drawing.kind !== "formControl";
          }).length >= 2;
        },
        run: (ctx) => {
          let t = target(ctx);
          t && t.session.alignDrawings(t.sheet, selectedDrawings(ctx), alignment);
        }
      })
    ),
    editing({
      id: "arrange.group",
      label: "Group",
      lock: locked,
      unavailable: (ctx) => sharedChart(ctx, selectedDrawings(ctx)) ? SHARED_CHART : "Select at least two drawings to group.",
      enabled: (ctx) => {
        let t = target(ctx);
        return !!t && canGroupDrawings(t.ws, selectedDrawings(ctx)) && !sharedChart(ctx, selectedDrawings(ctx));
      },
      run: (ctx) => {
        let t = target(ctx);
        if (!t) return;
        let index = t.session.groupDrawings(
          t.sheet,
          selectedDrawings(ctx),
          nextGroupName(t.ws, ctx.t("Group"))
        );
        index !== void 0 && setDrawingSelection(ctx, [index]);
      }
    }),
    editing({
      id: "arrange.regroup",
      label: "Regroup",
      lock: locked,
      unavailable: "Select the drawings you just ungrouped to regroup them.",
      enabled: (ctx) => {
        let t = target(ctx), workbook = ctx.workbook();
        return !!t && !!workbook && canRegroupDrawings(workbook, t.sheet, selectedDrawings(ctx));
      },
      run: (ctx) => {
        let t = target(ctx);
        if (!t) return;
        let index = t.session.regroupDrawings(t.sheet, selectedDrawings(ctx));
        index !== void 0 && setDrawingSelection(ctx, [index]);
      }
    }),
    editing({
      id: "arrange.ungroup",
      label: "Ungroup",
      lock: locked,
      unavailable: (ctx) => sharedChart(ctx, selectedDrawings(ctx)) ? SHARED_CHART : "Select a group to ungroup.",
      enabled: (ctx) => {
        let index = primary2(ctx);
        return index !== void 0 && !sharedChart(ctx, selectedDrawings(ctx)) && selectedDrawings(ctx).length === 1 && canUngroupDrawing(target(ctx)?.ws.drawings[index]);
      },
      run: (ctx) => {
        let t = target(ctx), index = primary2(ctx);
        t && index !== void 0 && setDrawingSelection(ctx, t.session.ungroupDrawing(t.sheet, index));
      }
    }),
    ...[
      [90, "right", "Rotate Right 90\xB0"],
      [-90, "left", "Rotate Left 90\xB0"]
    ].map(
      ([degrees, id, label]) => editing({
        id: "arrange.rotate-" + id,
        label,
        lock: locked,
        unavailable: ROTATE_UNAVAILABLE,
        enabled: hasTransformableSelection,
        run: (ctx) => {
          let t = target(ctx);
          t && t.session.batch(label, () => {
            for (let index of selectedDrawings(ctx))
              t.session.rotateDrawing(t.sheet, index, degrees);
          });
        }
      })
    ),
    ...[
      ["horizontal", "Flip Horizontal"],
      ["vertical", "Flip Vertical"]
    ].map(
      ([axis, label]) => editing({
        id: "arrange.flip-" + axis,
        label,
        lock: locked,
        unavailable: ROTATE_UNAVAILABLE,
        enabled: hasTransformableSelection,
        run: (ctx) => {
          let t = target(ctx);
          t && t.session.batch(label, () => {
            for (let index of selectedDrawings(ctx)) t.session.flipDrawing(t.sheet, index, axis);
          });
        }
      })
    )
  ];
}

// src/xlsx/ribbon/tabs/arrange.ts
function arrangeGroup() {
  return {
    id: "arrange",
    label: "Arrange",
    controls: [
      { kind: "button", command: "arrange.forward", size: "large" },
      { kind: "button", command: "arrange.backward", size: "large" },
      { kind: "button", command: "arrange.selection-pane", size: "large" },
      {
        kind: "stack",
        controls: [
          {
            kind: "menu",
            label: "Align",
            items: ALIGNMENTS.map(([id]) => ({ command: "arrange.align-" + id }))
          },
          {
            kind: "menu",
            label: "Group",
            items: [
              { command: "arrange.group" },
              { command: "arrange.regroup" },
              { command: "arrange.ungroup" }
            ]
          },
          {
            kind: "menu",
            label: "Rotate",
            items: [
              { command: "arrange.rotate-right" },
              { command: "arrange.rotate-left" },
              { command: "arrange.flip-horizontal" },
              { command: "arrange.flip-vertical" }
            ]
          }
        ]
      }
    ]
  };
}

// src/xlsx/ribbon/tabs/chart-format.ts
var button2 = (command, size = "large") => ({
  kind: "button",
  command,
  size,
  ...size === "small" ? { showLabel: true } : {}
}), shadow = (label, command) => ({
  kind: "menu",
  label,
  icon: "effects",
  items: [
    { command, label: "Drop Shadow", arg: true },
    { command, label: "No Shadow", arg: false }
  ]
});
function chartFormatTab() {
  return {
    id: "chart-format",
    label: "Format",
    deferControls: true,
    contextual: (ctx) => !!activeChart(ctx),
    groups: [
      {
        id: "current-selection",
        label: "Current Selection",
        controls: [
          {
            kind: "stack",
            controls: [
              {
                kind: "select",
                command: "chart.element",
                options: chartElementOptions,
                width: 150
              },
              button2("chart.format-selection", "small"),
              button2("chart.reset-style", "small")
            ]
          }
        ]
      },
      {
        id: "insert-shapes",
        label: "Insert Shapes",
        controls: [shapeGallery(), button2("insert.text-box")]
      },
      {
        id: "shape-styles",
        label: "Shape Styles",
        controls: [
          {
            kind: "gallery",
            command: "chart.shape-style",
            columns: 7,
            items: () => [],
            loadItems: async (ctx) => (await import('./drawing-format-styles-V65FRSVZ.js')).shapeStyleTiles(
              ctx.workbook(),
              ctx.t
            )
          },
          {
            kind: "stack",
            controls: [
              {
                kind: "color",
                command: "chart.shape-fill",
                label: "Shape Fill",
                icon: "xl-fillColor"
              },
              {
                kind: "color",
                command: "chart.shape-outline",
                label: "Shape Outline",
                icon: "line"
              },
              shadow("Shape Effects", "chart.shape-effects")
            ]
          }
        ]
      },
      {
        id: "word-art-styles",
        label: "WordArt Styles",
        controls: [
          {
            kind: "gallery",
            command: "chart.word-art-style",
            items: () => [],
            loadItems: async (ctx) => (await import('./drawing-format-styles-V65FRSVZ.js')).wordArtStyleTiles(ctx.t)
          },
          {
            kind: "stack",
            controls: [
              {
                kind: "color",
                command: "chart.text-fill",
                label: "Text Fill",
                icon: "xl-fontColor"
              },
              {
                kind: "color",
                command: "chart.text-outline",
                label: "Text Outline",
                icon: "xl-fontColor"
              }
            ]
          }
        ]
      },
      arrangeGroup(),
      { id: "size", label: "Size", controls: [button2("chart.size")] }
    ]
  };
}
function formatSelection(current, index) {
  let drawing = current.ws.drawings[index];
  if (drawing?.kind === "image" && !drawing.svgPartName)
    return { kind: "picture", current, index, drawing };
  if (drawing?.kind === "unsupported" && drawing.shape)
    return { kind: "shape", current, index, drawing, shape: drawing.shape };
}
function formatTabContext(ctx, kind) {
  let index = selectedDrawings(ctx).at(-1), drawing = index === void 0 ? void 0 : target(ctx)?.ws.drawings[index];
  return kind === "picture" ? drawing?.kind === "image" && !drawing.svgPartName : drawing?.kind === "unsupported" && !!drawing.shape;
}
var multiFormatActions = /* @__PURE__ */ new Set([
  "drawing.size",
  "drawing.shape-style",
  "drawing.shape-fill",
  "drawing.shape-outline",
  "drawing.shape-effects",
  "picture.style",
  "picture.border",
  "picture.effects",
  "picture.reset"
]);
function formatTargets(ctx, id) {
  let current = target(ctx), indices = selectedDrawings(ctx);
  if (!current || indices.length !== 1 && !multiFormatActions.has(id)) return [];
  let targets = [];
  for (let index of indices) {
    let selected2 = formatSelection(current, index);
    if (!selected2 || !canFormat(id, selected2)) return [];
    targets.push(selected2);
  }
  return targets;
}
var single = "Select one picture or shape on an editable sheet.", multiple = "Select pictures or shapes on an editable sheet.", shape = "Select a shape that supports this formatting.", wordArt = "Select a supported WordArt text box.", raster = "Select a supported raster picture without an artistic cache.", adjustments = "Select a picture with unambiguous adjustment settings.", shadow2 = "Select a picture or shape with editable frame effects.", drawingFormatActions = {
  "drawing.alt-text": ["Alt Text", single],
  "drawing.size": ["Size", multiple],
  "drawing.edit-shape": ["Edit Shape", shape],
  "drawing.shape-style": ["Shape Styles", shape],
  "drawing.shape-fill": ["Shape Fill", shape],
  "drawing.shape-outline": ["Shape Outline", shape],
  "drawing.shape-effects": ["Shape Effects", shadow2],
  "drawing.word-art-style": ["WordArt Styles", wordArt],
  "drawing.text-fill": ["Text Fill", wordArt],
  "drawing.text-outline": ["Text Outline", wordArt],
  "drawing.text-effects": ["Text Effects", wordArt],
  "picture.corrections": ["Corrections", adjustments],
  "picture.color": ["Color", adjustments],
  "picture.artistic-effects": ["Artistic Effects", "Artistic effects require a baked image cache."],
  "picture.compress": [
    "Compress Pictures",
    "Select a PNG or JPEG picture and use a browser with workers and OffscreenCanvas."
  ],
  "picture.change": ["Change Picture", raster],
  "picture.reset": ["Reset Picture", shadow2],
  "picture.style": ["Picture Styles", shadow2],
  "picture.border": ["Picture Border", multiple],
  "picture.effects": ["Picture Effects", shadow2],
  "picture.crop": ["Crop", "Select a picture with a standard stretch layout."]
}, drawingFormatIcons = {
  "drawing.alt-text": "xl-accessibility",
  "drawing.size": "fullscreen",
  "drawing.edit-shape": "pencil",
  "drawing.shape-style": "quickStyles",
  "drawing.shape-fill": "xl-fillColor",
  "drawing.shape-outline": "line",
  "drawing.shape-effects": "effects",
  "drawing.word-art-style": "insertWordArt",
  "drawing.text-fill": "xl-fontColor",
  "drawing.text-outline": "xl-fontColor",
  "drawing.text-effects": "effects",
  "picture.corrections": "xl-themeEffects",
  "picture.color": "xl-themeColors",
  "picture.artistic-effects": "effects",
  "picture.compress": "xl-pageSize",
  "picture.change": "picture",
  "picture.crop": "fitPage",
  "picture.reset": "reset",
  "picture.style": "quickStyles",
  "picture.border": "line",
  "picture.effects": "effects"
};
function canFormat(id, selected2) {
  if (id === "drawing.size") return true;
  if (selected2.kind === "shape") {
    id === "picture.border" && (id = "drawing.shape-outline"), id === "picture.effects" && (id = "drawing.shape-effects");
    let shape2 = selected2.shape;
    if (id.startsWith("picture.") || shape2.equationParagraphs) return false;
    if (id === "drawing.alt-text") return true;
    if (shape2.kind === "group") return false;
    switch (id) {
      case "drawing.edit-shape":
        return shape2.kind === "shape" && !shape2.textBox;
      case "drawing.shape-effects":
        return !shape2.effectDag;
      case "drawing.word-art-style":
      case "drawing.text-fill":
      case "drawing.text-outline":
      case "drawing.text-effects":
        return !!shape2.wordArt && !!shape2.text;
      default:
        return true;
    }
  }
  let image = selected2.drawing, effects2 = image.effects ?? [], hasArtistic = effects2.some((effect) => effect.kind === "artistic");
  switch (id) {
    case "picture.artistic-effects":
      return false;
    case "picture.change":
      return !hasArtistic;
    case "picture.compress":
      return !hasArtistic && ["image/png", "image/jpeg"].includes(image.contentType) && typeof Worker < "u" && typeof OffscreenCanvas < "u" && typeof createImageBitmap == "function";
    case "picture.reset":
    case "picture.style":
      return true;
    case "picture.effects":
    case "drawing.shape-effects":
      return !image.effectDag;
    case "picture.corrections":
      return effects2.filter(
        (effect) => effect.kind === "luminance" || effect.kind === "unsupported" && effect.name === "lum"
      ).length <= 1 && !effects2.some((effect) => effect.kind === "unsupported" && effect.name === "lum");
    case "picture.color":
      return effects2.filter((effect) => effect.kind === "grayscale").length <= 1;
    case "picture.crop":
      return !image.layout?.tile && !Object.values(image.layout?.fillRect ?? {}).some((n) => n !== 0);
    case "picture.border":
    case "drawing.shape-outline":
    case "drawing.alt-text":
      return true;
    default:
      return false;
  }
}
function drawingFormatCommands() {
  return Object.entries(drawingFormatActions).map(([key, [label, unavailable]]) => {
    let id = key, glyph = drawingFormatIcons[id];
    return editing({
      id,
      label,
      ...glyph ? { icon: glyph } : {},
      unavailable,
      lock: "objects",
      enabled: (ctx) => formatTargets(ctx, id).length > 0,
      run: async (ctx, arg) => {
        let targets = formatTargets(ctx, id), selected2 = targets.at(-1);
        if (!selected2) return;
        let {
          current: { session, sheet, ws },
          index
        } = selected2, { runDrawingFormat } = await import('./drawing-format-actions-JVD43XOX.js'), live = () => {
          let next = formatTargets(ctx, id);
          return next.length === targets.length && next.every(
            (item, i) => item.drawing === targets[i]?.drawing && item.index === targets[i]?.index && item.current.session === session && item.current.ws === ws
          ) && ctx.commands.isEnabled(id);
        }, apply = (intent) => live() ? targets.length === 1 ? session.formatDrawing(sheet, index, intent) : (session.batch(ctx.t(label), () => {
          for (let item of targets)
            if (!session.formatDrawing(sheet, item.index, intent))
              throw new Error(ctx.t(unavailable));
        }), true) : false;
        live() && await runDrawingFormat(ctx, selected2, live, apply, id, arg);
      }
    });
  });
}

// src/xlsx/ribbon/tabs/drawing-format.ts
var button3 = (command) => ({ kind: "button", command, size: "large" }), shapes = (command) => shapeGallery(command), effects = (label, command, shape2 = false) => ({
  kind: "menu",
  label,
  size: "large",
  icon: "effects",
  items: [
    { command, label: "Drop Shadow", arg: true },
    { command, label: "No Shadow", arg: false },
    // Shapes also take the other Office effects (Excel's Shape Effects submenus, one pick each).
    ...shape2 ? [
      {
        command,
        label: "Inner Shadow",
        arg: { effect: "innerShadow", preset: "insideTopLeft" }
      },
      { separator: true },
      { command, label: "Glow", arg: { effect: "glow", preset: "8:accent1" } },
      { command, label: "No Glow", arg: { effect: "glow", preset: null } },
      { separator: true },
      { command, label: "Soft Edges", arg: { effect: "softEdge", preset: "5" } },
      { command, label: "No Soft Edges", arg: { effect: "softEdge", preset: null } },
      { separator: true },
      { command, label: "Reflection", arg: { effect: "reflection", preset: "halfTouching" } },
      { command, label: "No Reflection", arg: { effect: "reflection", preset: null } }
    ] : []
  ]
});
function pictureFormatTab() {
  return {
    id: "picture-format",
    label: "Picture Format",
    deferControls: true,
    contextual: (ctx) => formatTabContext(ctx, "picture"),
    groups: [
      {
        id: "adjust",
        label: "Adjust",
        controls: [
          button3("picture.corrections"),
          {
            kind: "menu",
            label: "Color",
            size: "large",
            icon: "xl-themeColors",
            items: [
              { command: "picture.color", label: "Grayscale", arg: true },
              { command: "picture.color", label: "Original Color", arg: false }
            ]
          },
          button3("picture.artistic-effects"),
          button3("picture.compress"),
          button3("picture.change"),
          button3("picture.reset")
        ]
      },
      {
        id: "picture-styles",
        label: "Picture Styles",
        controls: [
          {
            kind: "gallery",
            command: "picture.style",
            columns: 7,
            items: () => [],
            loadItems: async () => (await import('./drawing-format-styles-V65FRSVZ.js')).pictureStyleTiles
          },
          button3("picture.border"),
          effects("Picture Effects", "picture.effects")
        ]
      },
      { id: "accessibility", label: "Accessibility", controls: [button3("drawing.alt-text")] },
      arrangeGroup(),
      { id: "size", label: "Size", controls: [button3("picture.crop"), button3("drawing.size")] }
    ]
  };
}
function shapeFormatTab() {
  return {
    id: "shape-format",
    label: "Shape Format",
    deferControls: true,
    contextual: (ctx) => formatTabContext(ctx, "shape"),
    groups: [
      {
        id: "insert-shapes",
        label: "Insert Shapes",
        controls: [
          shapes("insert.shapes"),
          shapes("drawing.edit-shape"),
          button3("insert.text-box")
        ]
      },
      {
        id: "shape-styles",
        label: "Shape Styles",
        controls: [
          {
            kind: "gallery",
            command: "drawing.shape-style",
            columns: 7,
            items: () => [],
            loadItems: async (ctx) => (await import('./drawing-format-styles-V65FRSVZ.js')).shapeStyleTiles(
              ctx.workbook(),
              ctx.t
            )
          },
          button3("drawing.shape-fill"),
          button3("drawing.shape-outline"),
          effects("Shape Effects", "drawing.shape-effects", true)
        ]
      },
      {
        id: "word-art-styles",
        label: "WordArt Styles",
        controls: [
          {
            kind: "gallery",
            command: "drawing.word-art-style",
            items: () => [],
            loadItems: async (ctx) => (await import('./drawing-format-styles-V65FRSVZ.js')).wordArtStyleTiles(ctx.t)
          },
          button3("drawing.text-fill"),
          button3("drawing.text-outline"),
          effects("Text Effects", "drawing.text-effects")
        ]
      },
      { id: "accessibility", label: "Accessibility", controls: [button3("drawing.alt-text")] },
      arrangeGroup(),
      { id: "size", label: "Size", controls: [button3("drawing.size")] }
    ]
  };
}
var sep2 = { separator: true }, fitOptions = [
  { value: "0", label: "Automatic" },
  ...Array.from({ length: 9 }, (_, index) => ({
    value: String(index + 1),
    label: String(index + 1)
  }))
];
function insertTab() {
  return {
    id: "insert",
    label: "Insert",
    groups: [
      {
        id: "tables",
        label: "Tables",
        controls: [
          { kind: "button", command: "insert.table", size: "large" },
          { kind: "button", command: "insert.pivot-table", size: "large" },
          { kind: "button", command: "insert.recommended-pivot-tables", size: "large" }
        ]
      },
      {
        id: "illustrations",
        label: "Illustrations",
        controls: [
          {
            kind: "menu",
            label: "Pictures",
            icon: icon("picture"),
            size: "large",
            items: [
              { command: "insert.picture-in-cell" },
              { command: "insert.pictures" },
              { command: "picture.place-in-cell" },
              { command: "picture.place-over-cells" },
              { command: "picture.cell-alt-text" }
            ]
          },
          shapeGallery(),
          { kind: "button", command: "insert.icons", size: "large" },
          { kind: "button", command: "insert.3d-models", size: "large" },
          { kind: "button", command: "insert.smartart", size: "large" },
          {
            kind: "menu",
            label: "Screenshot",
            icon: "fullscreen",
            size: "large",
            items: [{ command: "insert.screenshot" }, { command: "insert.screen-clipping" }]
          }
        ]
      },
      {
        id: "add-ins",
        label: "Add-ins",
        controls: [
          { kind: "button", command: "insert.get-add-ins", size: "large" },
          { kind: "button", command: "insert.my-add-ins", size: "large" }
        ]
      },
      {
        id: "charts",
        label: "Charts",
        launcher: "insert.chart",
        controls: [
          { kind: "button", command: "insert.chart", size: "large" },
          { kind: "button", command: "insert.pivot-chart", size: "large" },
          {
            kind: "stack",
            controls: CHART_TYPES.slice(0, 3).map(([type]) => ({
              kind: "button",
              command: `insert.chart-${type}`
            }))
          },
          {
            kind: "stack",
            controls: CHART_TYPES.slice(3, 6).map(([type]) => ({
              kind: "button",
              command: `insert.chart-${type}`
            }))
          }
        ]
      },
      {
        id: "sparklines",
        label: "Sparklines",
        controls: [
          { kind: "button", command: "insert.sparkline-line", size: "large" },
          { kind: "button", command: "insert.sparkline-column", size: "large" },
          { kind: "button", command: "insert.sparkline-stacked", size: "large" }
        ]
      },
      {
        id: "filters",
        label: "Filters",
        controls: [
          { kind: "button", command: "insert.slicer", size: "large" },
          { kind: "button", command: "insert.timeline", size: "large" }
        ]
      },
      {
        id: "links",
        label: "Links",
        controls: [{ kind: "button", command: "insert.link", size: "large" }]
      },
      {
        id: "forms",
        label: "Forms",
        controls: [{ kind: "button", command: "insert.forms", size: "large" }]
      },
      {
        id: "comments",
        label: "Comments",
        controls: [{ kind: "button", command: "insert.comment", size: "large" }]
      },
      {
        id: "text",
        label: "Text",
        controls: [
          { kind: "button", command: "insert.text-box", size: "large" },
          { kind: "button", command: "insert.header-footer", size: "large" }
        ]
      },
      {
        id: "symbols",
        label: "Symbols",
        controls: [
          { kind: "button", command: "insert.word-art", size: "large" },
          { kind: "button", command: "insert.object", size: "large" },
          { kind: "button", command: "insert.symbol", size: "large" },
          { kind: "button", command: "insert.equation", size: "large" },
          { kind: "button", command: "drawing.edit-equation" }
        ]
      }
    ]
  };
}
function pageLayoutTab() {
  return {
    id: "page-layout",
    label: "Page Layout",
    groups: [
      {
        id: "themes",
        label: "Themes",
        controls: [
          { kind: "gallery", command: "page.themes", items: themePresetItems },
          { kind: "gallery", command: "page.theme-colors", items: themePaletteItems },
          { kind: "gallery", command: "page.theme-fonts", items: themeFontItems },
          {
            kind: "gallery",
            command: "page.theme-effects",
            items: themeEffectItems,
            loadItems: loadThemeEffectItems
          }
        ]
      },
      {
        id: "page-setup",
        label: "Page Setup",
        launcher: "page.setup",
        controls: [
          {
            kind: "menu",
            label: "Margins",
            icon: "xl-margins",
            size: "large",
            items: [
              ...MARGIN_PRESETS.map(([id, label]) => ({ command: "page.margins", arg: id, label })),
              sep2,
              { command: "page.margins-custom" }
            ]
          },
          {
            kind: "menu",
            label: "Orientation",
            icon: "xl-pageOrientation",
            size: "large",
            items: [
              { command: "page.orientation-portrait" },
              { command: "page.orientation-landscape" }
            ]
          },
          {
            kind: "menu",
            label: "Size",
            icon: "xl-pageSize",
            size: "large",
            items: [
              ...PAPER_SIZES.map(([code, label]) => ({ command: "page.size", arg: code, label })),
              sep2,
              { command: "page.size-more" }
            ]
          },
          {
            kind: "menu",
            label: "Print Area",
            icon: "xl-printArea",
            size: "large",
            items: [{ command: "page.print-area-set" }, { command: "page.print-area-clear" }]
          },
          {
            kind: "menu",
            label: "Breaks",
            icon: "xl-printArea",
            size: "large",
            items: [
              { command: "page.break-row-insert" },
              { command: "page.break-col-insert" },
              sep2,
              { command: "page.break-row-remove" },
              { command: "page.break-col-remove" },
              sep2,
              { command: "page.breaks-reset" }
            ]
          },
          { kind: "button", command: "page.preview", size: "large" },
          { kind: "button", command: "page.print-titles", size: "large" },
          { kind: "button", command: "page.background", size: "large" },
          { kind: "button", command: "page.background-delete", size: "large" }
        ]
      },
      {
        id: "scale-to-fit",
        label: "Scale to Fit",
        launcher: "page.setup",
        controls: [
          {
            kind: "stack",
            controls: [
              { kind: "select", command: "page.fit-width", options: fitOptions, showLabel: true },
              { kind: "select", command: "page.fit-height", options: fitOptions, showLabel: true },
              {
                kind: "select",
                command: "page.scale",
                options: [],
                editable: true,
                showLabel: true,
                width: 58
              }
            ]
          }
        ]
      },
      arrangeGroup(),
      {
        id: "sheet-options",
        label: "Sheet Options",
        launcher: "page.setup",
        controls: [
          {
            kind: "stack",
            controls: [
              { kind: "toggle", command: "page.gridlines-view", showLabel: true },
              { kind: "toggle", command: "page.gridlines-print", showLabel: true }
            ]
          },
          {
            kind: "stack",
            controls: [
              { kind: "toggle", command: "page.headings-view", showLabel: true },
              { kind: "toggle", command: "page.headings-print", showLabel: true }
            ]
          }
        ]
      }
    ]
  };
}
var selectedGroups = /* @__PURE__ */ new WeakMap();
function hasSparklines(ctx) {
  let sheet = ctx.workbook()?.sheets[ctx.activeSheet()];
  if (!sheet) return false;
  let { active: active2, ranges } = ctx.selection.get(), first = ranges[0] ?? { start: active2, end: active2 };
  if (ranges.length <= 1 && first.start.row === first.end.row && first.start.col === first.end.col)
    return hasSparklineAt(sheet, first.start.row, first.start.col);
  let source = sheetSparklineGroups(sheet), hit = selectedGroups.get(ranges);
  if (hit?.source === source) return hit.hasSparklines;
  let hasSparklines2 = selectedSparklineGroups(sheet, ranges).length > 0;
  return selectedGroups.set(ranges, { source, hasSparklines: hasSparklines2 }), hasSparklines2;
}
function sparklineCommands() {
  return [
    ...[
      ["line", "Line Sparkline", "chartLine"],
      ["column", "Column Sparkline", "chartColumn"],
      ["stacked", "Win/Loss Sparkline", "chartColumn"]
    ].map(
      ([type, label, glyph]) => editing({
        id: `insert.sparkline-${type}`,
        label,
        icon: icon(glyph),
        lock: "objects",
        run: (ctx) => {
          ctx.dialogs.open("create-sparklines", { type });
        }
      })
    ),
    editing({
      id: "sparkline.settings",
      label: "Sparkline Settings",
      icon: icon("chartLine"),
      lock: "objects",
      enabled: hasSparklines,
      run: (ctx) => {
        ctx.dialogs.open("sparkline-settings");
      }
    }),
    ...[
      ["group", "Group Sparklines", "groupSparklines"],
      ["ungroup", "Ungroup Sparklines", "ungroupSparklines"]
    ].map(
      ([id, label, method]) => editing({
        id: `sparkline.${id}`,
        label,
        icon: icon("chartLine"),
        lock: "objects",
        enabled: hasSparklines,
        run: (ctx) => {
          let t = target(ctx);
          t && t.session[method](t.sheet, t.ranges);
        }
      })
    ),
    ...[
      ["selected", false, "Clear Selected Sparklines"],
      ["groups", true, "Clear Sparkline Groups"]
    ].map(
      ([id, whole, label]) => editing({
        id: `sparkline.clear-${id}`,
        label,
        icon: icon("clear"),
        lock: "objects",
        enabled: hasSparklines,
        run: (ctx) => {
          let t = target(ctx);
          t && t.session.deleteSparklines(t.sheet, t.ranges, whole);
        }
      })
    )
  ];
}

// src/xlsx/ribbon/tabs/sparkline.ts
function sparklineTab() {
  return {
    id: "sparkline",
    label: "Sparkline",
    contextual: hasSparklines,
    deferControls: true,
    groups: [
      {
        id: "sparkline",
        label: "Sparkline",
        controls: [{ kind: "button", command: "sparkline.settings", size: "large" }]
      },
      {
        id: "group",
        label: "Group",
        controls: [
          { kind: "button", command: "sparkline.group", size: "large" },
          { kind: "button", command: "sparkline.ungroup", size: "large" },
          {
            kind: "menu",
            label: "Clear Sparklines",
            icon: icon("clear"),
            size: "large",
            items: [{ command: "sparkline.clear-selected" }, { command: "sparkline.clear-groups" }]
          }
        ]
      }
    ]
  };
}
var contextual = (ctx) => !!selectedPivot(ctx), button4 = (command) => ({ kind: "button", command, showLabel: true }), toggle = (command) => ({ kind: "toggle", command, showLabel: true }), stack = (...controls) => ({ kind: "stack", controls }), menu = (label, ...ids) => ({
  kind: "menu",
  label,
  icon: "xl-table",
  size: "large",
  items: ids.map((command) => ({ command: `pivot.${command}` }))
});
function pivotAnalyzeTab() {
  return {
    id: "pivot-analyze",
    label: "PivotTable Analyze",
    contextual,
    deferControls: true,
    groups: [
      {
        id: "pivot-table",
        label: "PivotTable",
        controls: [stack(button4("pivot.name"), button4("pivot.settings"))]
      },
      {
        id: "active-field",
        label: "Active Field",
        controls: [
          stack(
            button4("pivot.field-settings"),
            button4("pivot.expand-field"),
            button4("pivot.collapse-field")
          ),
          stack(button4("pivot.drill-down"), button4("pivot.drill-up"))
        ]
      },
      {
        id: "group",
        label: "Group",
        controls: [
          stack(button4("pivot.group-selection"), button4("pivot.ungroup"), button4("pivot.group"))
        ]
      },
      {
        id: "filter",
        label: "Filter",
        controls: [
          stack(button4("insert.slicer"), button4("insert.timeline"), button4("pivot.connections")),
          stack(button4("pivot.condition"), button4("pivot.filter-field"))
        ]
      },
      {
        id: "data",
        label: "Data",
        controls: [
          {
            kind: "split",
            command: "pivot.refresh",
            label: "Refresh",
            size: "large",
            menu: [
              { command: "pivot.refresh", label: "Refresh" },
              { command: "pivot.refresh-all", label: "Refresh All" }
            ]
          },
          button4("pivot.source")
        ]
      },
      {
        id: "actions",
        label: "Actions",
        controls: [
          menu("Clear", "clear-filters", "delete"),
          menu("Select", "select"),
          button4("pivot.move")
        ]
      },
      {
        id: "calculations",
        label: "Calculations",
        controls: [menu("Fields, Items & Sets", "calculated-field", "calculated-item")]
      },
      {
        id: "tools",
        label: "Tools",
        controls: [stack(button4("insert.pivot-chart"), button4("insert.recommended-pivot-tables"))]
      },
      {
        id: "show",
        label: "Show",
        controls: [
          stack(
            toggle("pivot.field-list"),
            toggle("pivot.show-drill"),
            toggle("pivot.show-headers")
          )
        ]
      }
    ]
  };
}
var styleGallery = (ctx) => {
  if (!selectedPivot(ctx)) return [];
  let theme = ctx.workbook()?.theme ?? DEFAULT_THEME;
  return [
    { id: "", label: "None" },
    ...["Light", "Medium", "Dark"].flatMap(
      (family) => Array.from({ length: 28 }, (_, at) => {
        let index = at + 1, name = `PivotStyle${family}${index}`;
        return {
          id: name,
          label: ctx.t("{family} Style {n}", { family: ctx.t(family), n: index }),
          preview: tableStylePreview({ name, family, index }, theme)
        };
      })
    )
  ];
};
function pivotDesignTab() {
  return {
    id: "pivot-design",
    label: "PivotTable Design",
    contextual,
    deferControls: true,
    groups: [
      {
        id: "layout",
        label: "Layout",
        controls: [
          menu("Subtotals", "subtotal-none", "subtotal-bottom", "subtotal-top"),
          menu("Grand Totals", "totals-off", "totals-on", "totals-rows", "totals-columns"),
          menu(
            "Report Layout",
            "layout-compact",
            "layout-outline",
            "layout-tabular",
            "repeat-labels",
            "no-repeat-labels"
          ),
          menu("Blank Rows", "insert-blank-rows", "remove-blank-rows")
        ]
      },
      {
        id: "pivot-style-options",
        label: "PivotTable Style Options",
        controls: [
          stack(toggle("pivot.showRowHeaders"), toggle("pivot.showColHeaders")),
          stack(toggle("pivot.showRowStripes"), toggle("pivot.showColStripes"))
        ]
      },
      {
        id: "pivot-styles",
        label: "PivotTable Styles",
        controls: [{ kind: "gallery", command: "pivot.style", items: styleGallery }]
      }
    ]
  };
}

// src/xlsx/ribbon/tabs/index.ts
function commandTabs() {
  return [
    homeTab(),
    insertTab(),
    drawTab(),
    pageLayoutTab(),
    formulasTab(),
    dataTab(),
    reviewTab(),
    viewTab(),
    helpTab(),
    tableDesignTab(),
    chartDesignTab(),
    chartFormatTab(),
    pictureFormatTab(),
    shapeFormatTab(),
    graphicsFormatTab(),
    embeddedObjectTab(),
    smartArtDesignTab(),
    slicerTab(),
    timelineTab(),
    sparklineTab(),
    pivotAnalyzeTab(),
    pivotDesignTab()
  ];
}
var registered = false;
function registerSheetIcons() {
  if (!registered) {
    registered = true;
    for (let [name, d] of Object.entries(SHEET_ICONS)) registerIcon(`xl-${name}`, d);
  }
}
var ONE_WINDOW = "This editor shows one window per workbook. Open the workbook in another browser tab to see it twice.";
function selectedButton(ctx) {
  let t = target(ctx), indices = selectedDrawings(ctx), index = indices[0];
  if (!t || index === void 0 || indices.length !== 1 || ctx.collaborationActive?.() || ctx.host.hasAttribute("disable-macros"))
    return;
  let button5 = t.ws.drawings[index];
  return button5 && drawingMacro(button5) !== void 0 ? { t, index, button: button5 } : void 0;
}
function windowCommands() {
  let window2 = (id, label, glyph) => viewing({
    id,
    label,
    icon: icon(glyph),
    enabled: () => false,
    unavailable: ONE_WINDOW,
    run: () => {
    }
  });
  return [
    window2("view.new-window", "New Window", "newWindow"),
    window2("view.arrange-all", "Arrange All", "arrangeAll"),
    window2("view.hide-window", "Hide", "hideWindow"),
    window2("view.unhide-window", "Unhide", "unhideWindow"),
    window2("view.side-by-side", "View Side by Side", "sideBySide"),
    window2("view.switch-windows", "Switch Windows", "switchWindows"),
    viewing({
      id: "view.macros",
      label: "Macros",
      icon: icon("macros"),
      enabled: (ctx) => !!ctx.workbook() && !ctx.host.hasAttribute("disable-macros"),
      run: (ctx) => requestVbaCommand(ctx.host, "macros")
    }),
    editing({
      id: "view.assign-macro",
      label: "Assign Macro",
      icon: icon("macros"),
      lock: "objects",
      enabled: (ctx) => !!selectedButton(ctx) && !!ctx.buttonMacros,
      unavailable: "Ctrl+click a button, picture, shape or chart to select it.",
      run: async (ctx) => {
        let selected2 = selectedButton(ctx);
        if (!selected2) return;
        let { openButtonMacro } = await import('./button-macro-BZVKZ23X.js');
        selectedButton(ctx)?.button === selected2.button && await openButtonMacro(
          ctx,
          selected2.t.session,
          selected2.t.sheet,
          selected2.index,
          selected2.button
        );
      }
    })
  ];
}

// src/xlsx/page-views/header-edit-request.ts
var pending = /* @__PURE__ */ new WeakMap();
function requestHeaderEdit(ctx, sheet) {
  pending.set(ctx, sheet), ctx.requestRender();
}
function takeHeaderEditRequest(ctx) {
  let sheet = pending.get(ctx);
  return sheet ? (pending.delete(ctx), sheet === ctx.workbook()?.sheets[ctx.activeSheet()]) : false;
}
function hasHeaderEditRequest(ctx) {
  return pending.has(ctx);
}

// src/xlsx/commands/insert-annotations.ts
function insertAnnotationCommands() {
  return [
    editing({
      id: "insert.note",
      label: "New Note",
      icon: icon("commentNew"),
      lock: "objects",
      enabled: (ctx) => {
        let t = target(ctx);
        return !!t && !t.ws.comments.some(
          ({ address, replies }) => replies && address.row === t.active.row && address.col === t.active.col
        );
      },
      run: async (ctx) => {
        await ctx.dialogs.open("note");
      }
    }),
    editing({
      id: "insert.header-footer",
      label: "Header & Footer",
      icon: "header",
      lock: false,
      run: (ctx) => {
        let sheet = target(ctx)?.ws;
        sheet && (requestHeaderEdit(ctx, sheet), setViewMode(ctx, "pageLayout"));
      }
    })
  ];
}
function sheetPictureCommands() {
  return [
    editing({
      id: "page.background",
      label: "Background",
      icon: "background",
      lock: "objects",
      run: async (ctx) => {
        let t = target(ctx);
        if (!t) return;
        let file = await pickImage(ctx);
        if (!file) return;
        if (!Object.hasOwn(IMAGE_EXTENSIONS, file.type) || !file.size) {
          ctx.toast(
            ctx.t("This picture format is not supported. Use PNG, JPEG, GIF, BMP or WebP."),
            "warning"
          );
          return;
        }
        let bytes = new Uint8Array(await file.arrayBuffer()), live = target(ctx);
        live?.session !== t.session || live.ws !== t.ws || !ctx.commands.isEnabled("page.background") || t.session.setSheetBackground(live.sheet, { bytes, contentType: file.type });
      }
    }),
    editing({
      id: "page.background-delete",
      label: "Delete Background",
      icon: "background",
      lock: "objects",
      enabled: (ctx) => {
        let sheet = target(ctx)?.ws;
        return !!(sheet?.backgroundPicture || sheet?.preserved.has("picture"));
      },
      run: (ctx) => {
        let t = target(ctx);
        t && t.session.setSheetBackground(t.sheet, void 0);
      }
    })
  ];
}
var styles = [
  ["showRowHeaders", "Row Headers", true],
  ["showColHeaders", "Column Headers", true],
  ["showRowStripes", "Banded Rows", false],
  ["showColStripes", "Banded Columns", false]
];
function pivotDesignCommands() {
  return [
    ...["compact", "outline", "tabular"].map(
      (layout, index) => patchCommand(
        `layout-${layout}`,
        ["Compact Form", "Outline Form", "Tabular Form"][index],
        () => ({
          layout,
          subtotalPosition: layout === "tabular" ? "bottom" : "top"
        }),
        { checked: (ctx) => (selectedPivot(ctx)?.pivot.layout ?? "tabular") === layout }
      )
    ),
    ...["top", "bottom", "none"].map(
      (position, index) => patchCommand(
        `subtotal-${position}`,
        ["Show All Subtotals at Top", "Show All Subtotals at Bottom", "Do Not Show Subtotals"][index],
        (pivot) => ({
          subtotals: position !== "none",
          fieldSubtotals: position === "none" ? [...pivotRowFields(pivot), ...pivotColumnFields(pivot)].map((field2) => ({
            field: field2,
            functions: []
          })) : (pivot.fieldSubtotals ?? []).filter(({ functions }) => functions.length),
          ...position === "none" ? {} : {
            subtotalPosition: position,
            ...position === "top" && (pivot.layout ?? "tabular") === "tabular" ? { layout: "outline" } : {}
          }
        })
      )
    ),
    ...[
      ["off", false, false, "Off for Rows and Columns"],
      ["on", true, true, "On for Rows and Columns"],
      ["rows", true, false, "On for Rows Only"],
      ["columns", false, true, "On for Columns Only"]
    ].map(
      ([id, rowGrandTotals, colGrandTotals, label]) => patchCommand(`totals-${id}`, label, () => ({ display: { rowGrandTotals, colGrandTotals } }), {
        checked: (ctx) => {
          let display = selectedPivot(ctx)?.pivot.display;
          return (display?.rowGrandTotals ?? true) === rowGrandTotals && (display?.colGrandTotals ?? true) === colGrandTotals;
        }
      })
    ),
    ...[true, false].map(
      (repeatLabels) => patchCommand(
        repeatLabels ? "repeat-labels" : "no-repeat-labels",
        repeatLabels ? "Repeat All Item Labels" : "Do Not Repeat Item Labels",
        () => ({ repeatLabels }),
        {
          enabled: (ctx) => {
            let pivot = selectedPivot(ctx)?.pivot;
            return !!pivot && pivot.layout !== "compact" && (!!pivot.secondRowField || pivot.valuesAxis === "rows");
          },
          unavailable: "Select an outline or tabular PivotTable with multiple row fields."
        }
      )
    ),
    ...[true, false].map(
      (blankRows) => patchCommand(
        blankRows ? "insert-blank-rows" : "remove-blank-rows",
        blankRows ? "Insert Blank Line After Each Item" : "Remove Blank Line After Each Item",
        () => ({ display: { blankRows } }),
        {
          enabled: multiRows,
          unavailable: "Select a PivotTable with multiple row fields and Values on columns."
        }
      )
    ),
    ...styles.map(
      ([flag, label, fallback]) => patchCommand(
        flag,
        label,
        (pivot) => ({
          display: { style: { [flag]: !(pivot.display?.style?.[flag] ?? fallback) } }
        }),
        {
          checked: (ctx) => selectedPivot(ctx)?.pivot.display?.style?.[flag] ?? fallback
        }
      )
    ),
    pivotEdit({
      id: "pivot.style",
      label: "PivotTable Styles",
      value: (ctx) => selectedPivot(ctx)?.pivot.display?.style?.name ?? "",
      run: (ctx, name) => {
        let selected2 = selectedPivot(ctx);
        selected2 && typeof name == "string" && selected2.t.session.updatePivotTable(selected2.t.sheet, selected2.pivot.name, {
          display: { style: { name } }
        });
      }
    })
  ];
}

// src/xlsx/comments-pane-slot.ts
var panes2 = /* @__PURE__ */ new WeakMap();
function commentsPaneOpen(ctx) {
  return panes2.get(ctx)?.element.hidden === false;
}
async function toggleCommentsPane(ctx, opener) {
  await panes2.get(ctx)?.toggle(opener ?? modalActiveElement(ctx.root));
}
function createCommentsPaneSlot(ctx) {
  let element = ctx.host.ownerDocument.createElement("aside");
  element.className = "xve-comments-pane", element.hidden = true, element.tabIndex = -1;
  let pane, pending2 = false;
  return panes2.set(ctx, {
    element,
    async toggle(opener) {
      if (!pending2) {
        if (!pane) {
          pending2 = true;
          try {
            let { createCommentsPane } = await import('./comments-pane-6ZDF3BI3.js');
            if (!element.isConnected) return;
            pane = createCommentsPane(ctx, element);
          } finally {
            pending2 = false;
          }
        }
        pane?.toggle(opener);
      }
    }
  }), { element, refresh: () => pane?.refresh() };
}

// src/xlsx/accessibility-pane-slot.ts
var panes3 = /* @__PURE__ */ new WeakMap();
function accessibilityPaneOpen(ctx) {
  return panes3.get(ctx)?.element.hidden === false;
}
async function toggleAccessibilityPane(ctx, opener) {
  await panes3.get(ctx)?.toggle(opener ?? modalActiveElement(ctx.root));
}
function createAccessibilityPaneSlot(ctx) {
  let element = ctx.host.ownerDocument.createElement("aside");
  element.className = "xve-selection-pane xve-a11y-pane", element.hidden = true, element.tabIndex = -1;
  let pane, pending2 = false;
  return panes3.set(ctx, {
    element,
    async toggle(opener) {
      if (!pending2) {
        if (!pane) {
          pending2 = true;
          try {
            let { createAccessibilityPane } = await import('./accessibility-pane-ZFLJXYE4.js');
            if (!element.isConnected) return;
            pane = createAccessibilityPane(ctx, element);
          } finally {
            pending2 = false;
          }
        }
        pane?.toggle(opener);
      }
    }
  }), { element, refresh: () => pane?.refresh() };
}
var showAll = /* @__PURE__ */ new WeakMap(), pinned = /* @__PURE__ */ new WeakMap(), navigated = /* @__PURE__ */ new WeakMap(), activeSheet = (ctx) => ctx.workbook()?.sheets[ctx.activeSheet()], isNote = (comment) => comment.replies === void 0, noteShown = (comment) => comment.noteBox?.visible === true;
function allNotesShown(ctx) {
  let sheet = activeSheet(ctx);
  if (!sheet) return false;
  if (showAll.get(ctx)?.has(sheet)) return true;
  let notes = sheet.comments.filter(isNote);
  return notes.length > 0 && notes.every(noteShown);
}
var canSaveVisibility = (ctx) => !ctx.readOnly() && !sheetLocked(ctx, "objects");
function toggleAllNotes(ctx) {
  let sheet = activeSheet(ctx);
  if (!sheet) return;
  let shown3 = allNotesShown(ctx), sheets = showAll.get(ctx);
  sheets || showAll.set(ctx, sheets = /* @__PURE__ */ new WeakSet());
  let t = target(ctx);
  t && canSaveVisibility(ctx) ? (sheets.delete(sheet), t.session.setNotesVisible(t.sheet, !shown3)) : shown3 ? sheets.delete(sheet) : sheets.add(sheet), navigated.delete(ctx), ctx.grid()?.invalidate(), ctx.requestRender();
}
var noteKey = (at) => `${at.row}:${at.col}`;
function notePinned(ctx, sheet, at) {
  let note = sheet.comments.find((c) => c.address.row === at.row && c.address.col === at.col);
  return note !== void 0 && isNote(note) && noteShown(note) || (pinned.get(ctx)?.get(sheet)?.has(noteKey(at)) ?? false);
}
function toggleNotePinned(ctx, sheet, at) {
  let t = target(ctx);
  if (t && t.ws === sheet && canSaveVisibility(ctx)) {
    let shown3 = notePinned(ctx, sheet, at);
    pinned.get(ctx)?.get(sheet)?.delete(noteKey(at)), t.session.setNotesVisible(t.sheet, !shown3, [at]);
  } else {
    let sheets = pinned.get(ctx);
    sheets || pinned.set(ctx, sheets = /* @__PURE__ */ new WeakMap());
    let keys = sheets.get(sheet);
    keys || sheets.set(sheet, keys = /* @__PURE__ */ new Set());
    let key = noteKey(at);
    keys.delete(key) || keys.add(key);
  }
  ctx.grid()?.invalidate(), ctx.requestRender();
}
function showNavigatedNote(ctx, sheet, at) {
  navigated.set(ctx, { sheet, at }), ctx.grid()?.invalidate();
}
function renderAnnotation(popup, comment) {
  let { ownerDocument: doc } = popup;
  popup.replaceChildren();
  for (let record of [comment, ...comment.replies ?? []]) {
    let author = h(doc, "b");
    author.textContent = `${record.author}:`, popup.append(author, doc.createTextNode(record.text));
  }
}
function placeAnnotationPopup(popup, box, width, height) {
  popup.style.left = `${Math.max(0, Math.min(box.x + box.w + 6, width - popup.offsetWidth))}px`, popup.style.top = `${Math.max(0, Math.min(box.y, height - popup.offsetHeight))}px`;
}
function installNotePopups(view) {
  let { ctx } = view, popups = /* @__PURE__ */ new Map(), paint = () => {
    let sheet = view.sheet(), g = view.geometry, selected2 = navigated.get(ctx), all = allNotesShown(ctx), pins = sheet ? pinned.get(ctx)?.get(sheet) : void 0, saved = sheet?.comments.some((c) => isNote(c) && noteShown(c)) ?? false;
    if (!all && selected2?.sheet !== sheet && !pins?.size && !saved && !popups.size) return;
    let showing = /* @__PURE__ */ new Set();
    if (sheet && (all || saved || selected2?.sheet === sheet || pins?.size)) {
      let { rows, cols, frozenRows, frozenCols } = view.visible, visibleRows = /* @__PURE__ */ new Set([...rows, ...frozenRows]), visibleCols = /* @__PURE__ */ new Set([...cols, ...frozenCols]);
      for (let note of sheet.comments) {
        let at = note.address;
        if (!isNote(note) || !visibleRows.has(at.row) || !visibleCols.has(at.col) || !all && !noteShown(note) && !pins?.has(noteKey(at)) && (selected2?.sheet !== sheet || at.row !== selected2.at.row || at.col !== selected2.at.col))
          continue;
        let box = g.rangeBox({ start: at, end: at });
        if (box.w <= 0 || box.h <= 0 || box.x >= g.width || box.y >= g.height) continue;
        let key = `${at.row}:${at.col}`;
        showing.add(key);
        let popup = popups.get(key);
        popup || (popup = h(view.doc, "div", "xg-popup xg-tip", {
          role: "note",
          "aria-label": formatAddress(at),
          "data-note": key
        }), popups.set(key, popup), view.view.append(popup)), renderAnnotation(popup, note), placeAnnotationPopup(popup, box, g.width, g.height);
      }
    }
    for (let [key, popup] of popups)
      showing.has(key) || (popup.remove(), popups.delete(key));
  };
  view.hooks.add(paint);
  let offSelection = ctx.selection.onChange(({ active: active2, sheet }) => {
    let note = navigated.get(ctx);
    note && (note.sheet !== ctx.workbook()?.sheets[sheet] || note.at.row !== active2.row || note.at.col !== active2.col) && navigated.delete(ctx);
  });
  return () => {
    offSelection(), view.hooks.delete(paint);
    for (let popup of popups.values()) popup.remove();
  };
}
var commentAt = (ctx) => {
  let t = target(ctx);
  return t?.ws.comments.find(
    (c) => c.address.row === t.active.row && c.address.col === t.active.col
  );
}, inSelection = (ranges, c) => ranges.some(
  (r) => c.address.row >= r.start.row && c.address.row <= r.end.row && c.address.col >= r.start.col && c.address.col <= r.end.col
), compareAddress = (a, b) => a.row - b.row || a.col - b.col;
function step(ctx, delta, notesOnly = false) {
  let t = target(ctx);
  if (!t) return;
  let list = t.ws.comments.filter((comment) => !notesOnly || isNote(comment)).sort((a, b) => delta * compareAddress(a.address, b.address)), next = list.find((comment) => delta * compareAddress(comment.address, t.active) > 0) ?? list[0];
  if (!next) return;
  let at = { ...next.address };
  ctx.selection.set({ active: at, anchor: at, ranges: [{ start: at, end: at }] }), ctx.grid()?.scrollTo(at), notesOnly && showNavigatedNote(ctx, t.ws, at);
}
var noteAtActive = (ctx) => {
  let found = commentAt(ctx);
  return found && isNote(found) ? found : void 0;
}, NO_PROVIDER = "Your host did not configure this proofing service.", hasNotes = (ctx) => target(ctx)?.ws.comments.some(isNote) ?? false;
function reviewCommands() {
  return [
    viewing({
      id: "review.statistics",
      label: "Workbook Statistics",
      icon: icon("statistics"),
      run: (ctx) => {
        ctx.dialogs.open("workbook-statistics");
      }
    }),
    editing({
      id: "review.new-comment",
      label: "New Comment",
      icon: icon("commentNew"),
      shortcut: "Shift+F2",
      lock: "objects",
      run: (ctx) => {
        ctx.dialogs.open("comment");
      }
    }),
    editing({
      id: "review.delete-comment",
      label: "Delete Comment",
      icon: icon("commentDelete"),
      lock: "objects",
      enabled: (ctx) => {
        let t = target(ctx);
        return !!t && t.ws.comments.some(
          (c) => t.ranges.some(
            (r) => c.address.row >= r.start.row && c.address.row <= r.end.row && c.address.col >= r.start.col && c.address.col <= r.end.col
          )
        );
      },
      run: (ctx) => {
        let t = target(ctx);
        if (!t) return;
        let doomed = t.ws.comments.filter(
          (c) => t.ranges.some(
            (r) => c.address.row >= r.start.row && c.address.row <= r.end.row && c.address.col >= r.start.col && c.address.col <= r.end.col
          )
        );
        t.session.batch("Delete comment", () => {
          for (let c of doomed)
            t.session.setComment(t.sheet, c.address, void 0, ctx.authorName());
        });
      }
    }),
    viewing({
      id: "review.previous-comment",
      label: "Previous Comment",
      icon: icon("previous"),
      enabled: (ctx) => !!target(ctx)?.ws.comments.length,
      run: (ctx) => step(ctx, -1)
    }),
    viewing({
      id: "review.next-comment",
      label: "Next Comment",
      icon: icon("next"),
      enabled: (ctx) => !!target(ctx)?.ws.comments.length,
      run: (ctx) => step(ctx, 1)
    }),
    viewing({
      id: "review.show-comments",
      label: "Show Comments",
      icon: icon("commentShow"),
      checked: commentsPaneOpen,
      run: (ctx, opener) => toggleCommentsPane(ctx, opener instanceof HTMLElement ? opener : void 0)
    }),
    viewing({
      id: "review.previous-note",
      label: "Previous Note",
      icon: icon("previous"),
      enabled: hasNotes,
      run: (ctx) => step(ctx, -1, true)
    }),
    viewing({
      id: "review.next-note",
      label: "Next Note",
      icon: icon("next"),
      enabled: hasNotes,
      run: (ctx) => step(ctx, 1, true)
    }),
    viewing({
      id: "review.show-all-notes",
      label: "Show All Notes",
      icon: icon("commentShow"),
      enabled: (ctx) => allNotesShown(ctx) || hasNotes(ctx),
      checked: allNotesShown,
      run: toggleAllNotes
    }),
    editing({
      id: "review.edit-note",
      label: "Edit Note",
      icon: icon("commentNew"),
      lock: "objects",
      enabled: (ctx) => !!noteAtActive(ctx),
      unavailable: "Select a cell with a note.",
      run: async (ctx) => {
        await ctx.dialogs.open("note");
      }
    }),
    editing({
      id: "review.delete-note",
      label: "Delete Note",
      icon: icon("commentDelete"),
      lock: "objects",
      enabled: (ctx) => {
        let t = target(ctx);
        return !!t && t.ws.comments.some((c) => isNote(c) && inSelection(t.ranges, c));
      },
      unavailable: "Select a cell with a note.",
      run: (ctx) => {
        let t = target(ctx);
        if (!t) return;
        let doomed = t.ws.comments.filter((c) => isNote(c) && inSelection(t.ranges, c));
        t.session.batch("Delete note", () => {
          for (let c of doomed)
            t.session.setComment(t.sheet, c.address, void 0, ctx.authorName());
        });
      }
    }),
    viewing({
      id: "review.show-hide-note",
      label: "Show/Hide Note",
      icon: icon("commentShow"),
      enabled: (ctx) => !!noteAtActive(ctx),
      unavailable: "Select a cell with a note.",
      checked: (ctx) => {
        let t = target(ctx);
        return !!t && !!noteAtActive(ctx) && notePinned(ctx, t.ws, t.active);
      },
      run: (ctx) => {
        let t = target(ctx);
        t && noteAtActive(ctx) && toggleNotePinned(ctx, t.ws, t.active);
      }
    }),
    editing({
      id: "review.convert-to-comments",
      label: "Convert to Comments",
      icon: icon("commentNew"),
      lock: "objects",
      enabled: (ctx) => !!ctx.workbook()?.sheets.some((sheet) => sheet.comments.some(isNote)),
      unavailable: "This workbook has no notes to convert.",
      run: async (ctx) => {
        let t = target(ctx);
        if (!t) return;
        let sheets = t.workbook.sheets.flatMap(
          (sheet, index) => sheet.comments.some(isNote) ? [{ sheet, index }] : []
        ), open = sheets.filter(
          ({ sheet }) => !sheet.protection?.sheet || sheet.protection.allow?.includes("objects")
        ), skipped = sheets.filter((entry) => !open.includes(entry));
        if (!open.length)
          return void ctx.toast(
            ctx.t("Notes on protected sheets were not converted: {sheets}.", {
              sheets: skipped.map(({ sheet }) => sheet.name).join(", ")
            }),
            "warning"
          );
        if (!await confirmDialog$1(ctx, {
          heading: "Convert to Comments",
          message: "Convert all notes in this workbook to comments? Notes become threaded comments.",
          okLabel: "Convert"
        })) return;
        let count = 0;
        t.session.batch("Convert notes to comments", () => {
          for (let { index } of open) count += t.session.convertNotesToComments(index);
        }), ctx.toast(
          ctx.t(
            count === 1 ? "{count} note converted to a comment." : "{count} notes converted to comments.",
            { count }
          ),
          "info"
        ), skipped.length && ctx.toast(
          ctx.t("Notes on protected sheets were not converted: {sheets}.", {
            sheets: skipped.map(({ sheet }) => sheet.name).join(", ")
          }),
          "warning"
        );
      }
    }),
    viewing({
      id: "review.accessibility",
      label: "Check Accessibility",
      icon: icon("accessibility"),
      checked: accessibilityPaneOpen,
      run: (ctx, opener) => toggleAccessibilityPane(ctx, opener instanceof HTMLElement ? opener : void 0)
    }),
    editing({
      id: "review.spelling",
      label: "Spelling",
      icon: icon("spelling"),
      shortcut: "F7",
      lock: "cells",
      enabled: (ctx) => !!customizationOf(ctx).proofing.spelling,
      unavailable: NO_PROVIDER,
      run: async (ctx) => (await import('./spelling-455LYKQT.js')).openSpelling(ctx)
    }),
    editing({
      id: "review.thesaurus",
      label: "Thesaurus",
      icon: icon("thesaurus"),
      shortcut: "Shift+F7",
      lock: "cells",
      enabled: (ctx) => !!customizationOf(ctx).proofing.thesaurus,
      unavailable: NO_PROVIDER,
      run: async (ctx) => (await import('./proofing-tools-KQLAXCZC.js')).openThesaurus(ctx)
    }),
    editing({
      id: "review.translate",
      label: "Translate",
      icon: icon("translate"),
      lock: "cells",
      enabled: (ctx) => !!customizationOf(ctx).proofing.translation?.languages.length,
      unavailable: NO_PROVIDER,
      run: async (ctx) => (await import('./proofing-tools-KQLAXCZC.js')).openTranslate(ctx)
    }),
    editing({
      id: "review.protect-sheet",
      label: "Protect Sheet",
      icon: icon("protectSheet"),
      lock: false,
      checked: (ctx) => !!target(ctx)?.ws.protection?.sheet,
      run: async (ctx) => {
        let t = target(ctx);
        if (t) {
          if (!t.ws.protection?.sheet) return void ctx.dialogs.open("protect-sheet");
          await unprotectSheet(ctx);
        }
      }
    }),
    editing({
      id: "review.protect-workbook",
      label: "Protect Workbook",
      icon: icon("protectWorkbook"),
      lock: false,
      checked: (ctx) => ctx.workbook()?.structureLocked === true,
      run: async (ctx) => {
        await toggleWorkbookProtection(ctx) && ctx.toast(
          ctx.t(
            ctx.workbook()?.structureLocked ? "Workbook structure is protected." : "Workbook structure is no longer protected."
          ),
          "info"
        );
      }
    })
  ];
}

// src/xlsx/commands/index.ts
function allCommands() {
  return [
    ...clipboardCommands(),
    ...fontCommands(),
    ...alignmentCommands(),
    ...numberCommands(),
    ...styleCommands(),
    ...cellCommands(),
    ...editingCommands(),
    ...insertNowCommands(),
    ...insertCommands(),
    ...addInCommands(),
    ...insertShapeCommands(),
    ...drawCommands(),
    ...arrangeCommands(),
    ...drawingFormatCommands(),
    ...insertAnnotationCommands(),
    ...sheetPictureCommands(),
    ...localObjectCommands(),
    ...sparklineCommands(),
    ...pivotCommands(),
    ...pivotAnalyzeCommands(),
    ...pivotDesignCommands(),
    ...slicerCommands(),
    ...pageLayoutCommands(),
    ...pageBreakCommands(),
    ...formulaCommands(),
    ...dataCommands(),
    ...connectionCommands(),
    ...whatIfCommands(),
    ...reviewCommands(),
    ...viewCommands(),
    ...windowCommands(),
    ...contextualCommands(),
    chartSeriesCommand(),
    chartAreaCommand(),
    ...chartFormatTabCommands(),
    ...smartArtCommands()
  ];
}
function installCommands(ctx) {
  return registerSheetIcons(), ctx.commands.registerAll(allCommands()), registerDialogs(ctx), registerRibbonTabs(commandTabs()), installFormatPainter(ctx);
}
var normalize = (text3) => text3.replace(/\r\n/g, `
`).replace(/\n+$/, "");
function createGridClipboard(host) {
  let { ctx, sink } = host, internal, internalSheet = 0, pendingNative, marquee = false, shown3, listeners = /* @__PURE__ */ new Set(), setMarquee = (range2, sheet) => {
    shown3 = range2 ? { range: range2, sheet } : void 0, host.setMarquee(range2, sheet);
    for (let listener of listeners) listener(shown3);
  }, lastRange = () => {
    let ranges = ctx.selection.get().ranges;
    return ranges[ranges.length - 1];
  }, refused = (cut) => customizationOf(ctx).commands.has(cut ? "edit.cut" : "edit.copy"), copy = (cut) => {
    if (refused(cut)) return;
    let session = ctx.session(), range2 = lastRange();
    if (!session || !range2) return;
    let ranges = ctx.selection.get().ranges, sheet = ctx.activeSheet(), payload;
    try {
      if (ranges.length > 1 && cut) throw new RangeError(CUT_MULTIPLE);
      payload = ranges.length > 1 ? session.copyAreas(sheet, ranges) : cut && !ctx.readOnly() ? session.cut(sheet, range2) : session.copy(sheet, range2);
    } catch (error) {
      ctx.toast(ctx.t(error instanceof Error ? error.message : String(error)), "warning");
      return;
    }
    return internal = payload, internalSheet = sheet, marquee = true, setMarquee(ranges.length > 1 ? ranges[0] ?? range2 : range2, sheet), payload;
  }, clearMarquee = () => marquee ? (marquee = false, internal?.cut && (internal = { ...internal, cut: false }), setMarquee(void 0, internalSheet), true) : false, apply = (payload, mode) => {
    let session = ctx.session(), at = lastRange();
    if (!session || !at || ctx.readOnly()) return false;
    let areas = ctx.selection.get().ranges;
    try {
      let wasCut = typeof payload != "string" && payload.cut, range2 = areas.length > 1 ? pasteAreas(session, ctx.activeSheet(), areas, payload, mode) : session.paste(ctx.activeSheet(), at, payload, mode);
      return host.selectRange(range2), typeof payload != "string" && wasCut && (internal = { ...payload, cut: !1 }, clearMarquee()), !0;
    } catch (error) {
      return ctx.toast(ctx.t(error instanceof Error ? error.message : String(error)), "warning"), false;
    }
  }, paste = (data, mode = "all") => {
    let text3 = data.text ?? "";
    if (internal && (text3 === "" || normalize(text3) === normalize(internal.tsv)))
      return apply(internal, mode);
    let workbook = ctx.workbook();
    if (data.html && workbook) {
      let base = workbook.styles[0], cells = base ? parseHtmlTable(data.html, base, { date1904: workbook.date1904 }) : void 0;
      if (cells && cells.rows > 0) return apply({ tsv: text3, html: data.html, cells }, mode);
    }
    return text3 ? apply(text3, mode) : false;
  }, onCopy = (event) => {
    if (refused(event.type === "cut")) {
      event.preventDefault();
      return;
    }
    if (host.isEditing()) return;
    let payload = pendingNative ?? copy(event.type === "cut");
    pendingNative = void 0, sink.value = "", !(!payload || !event.clipboardData) && (event.preventDefault(), event.clipboardData.setData("text/plain", payload.tsv), event.clipboardData.setData("text/html", payload.html));
  }, onPaste = (event) => {
    if (host.isEditing()) return;
    event.preventDefault();
    let data = event.clipboardData;
    paste({ html: data?.getData("text/html") ?? "", text: data?.getData("text/plain") ?? "" });
  }, attached = /* @__PURE__ */ new Set(), attach = (target52, accept = () => true) => {
    let copyListener = ((event) => accept(event) && onCopy(event)), pasteListener = ((event) => accept(event) && onPaste(event));
    target52.addEventListener("copy", copyListener), target52.addEventListener("cut", copyListener), target52.addEventListener("paste", pasteListener);
    let detach = () => {
      attached.delete(detach), target52.removeEventListener("copy", copyListener), target52.removeEventListener("cut", copyListener), target52.removeEventListener("paste", pasteListener);
    };
    return attached.add(detach), detach;
  }, detachSink = attach(sink);
  return {
    attach,
    marquee: () => shown3,
    onMarquee(listener) {
      return listeners.add(listener), () => {
        listeners.delete(listener);
      };
    },
    copy,
    clearMarquee,
    paste,
    internal: () => internal,
    prepareNativeCopy(cut) {
      pendingNative = copy(cut), pendingNative && (sink.value = pendingNative.tsv || " ", sink.select());
    },
    async writeSystem(cut) {
      let payload = copy(cut);
      if (!payload) return false;
      let clipboard = typeof navigator > "u" ? void 0 : navigator.clipboard;
      try {
        if (clipboard?.write && typeof ClipboardItem < "u")
          return await clipboard.write([
            new ClipboardItem({
              "text/plain": new Blob([payload.tsv], { type: "text/plain" }),
              "text/html": new Blob([payload.html], { type: "text/html" })
            })
          ]), !0;
        if (clipboard?.writeText)
          return await clipboard.writeText(payload.tsv), !0;
      } catch {
      }
      return false;
    },
    async pasteSystem(mode = "all") {
      let clipboard = typeof navigator > "u" ? void 0 : navigator.clipboard;
      try {
        if (clipboard?.read) {
          let items2 = await clipboard.read(), html = "", text3 = "";
          for (let item of items2)
            !html && item.types.includes("text/html") && (html = await (await item.getType("text/html")).text()), !text3 && item.types.includes("text/plain") && (text3 = await (await item.getType("text/plain")).text());
          return paste({ html, text: text3 }, mode);
        }
        if (clipboard?.readText) return paste({ text: await clipboard.readText() }, mode);
      } catch {
        return internal ? apply(internal, mode) : (ctx.toast(
          ctx.t("The browser didn't allow access to the clipboard. Use Ctrl+V to paste."),
          "warning"
        ), false);
      }
      return internal ? apply(internal, mode) : false;
    },
    destroy() {
      detachSink();
      for (let detach of [...attached]) detach();
      listeners.clear();
    }
  };
}

// src/xlsx/grid/ink-early.ts
var PENS = /* @__PURE__ */ new Set(["pen", "pencil", "highlighter"]), SVG = "http://www.w3.org/2000/svg", EarlyInk = class {
  #view;
  #strokes = [];
  #listeners = new AbortController();
  #preview;
  /** The loaded surface's stroke handler: a stroke finished after it loaded goes straight to it. */
  deliver;
  constructor(view) {
    this.#view = view;
  }
  /** Records the stroke a press on the cells starts with `tool`, until the pointer is released. */
  press(event, tool2) {
    if (!tool2 || !PENS.has(tool2.tool)) return;
    let el4 = event.currentTarget, start = event.timeStamp, samples = [], line = this.#line(tool2), add = (sample) => {
      let { x, y } = this.#view.clientToView(sample.clientX, sample.clientY), pressure = sample.pointerType === "mouse" ? 0.5 : sample.pressure || 0.5;
      samples.push({ x, y, pressure, time: Math.max(0, sample.timeStamp - start) }), line.setAttribute("points", samples.map((point2) => `${point2.x},${point2.y}`).join(" "));
    }, gesture = new AbortController(), signal = AbortSignal.any([gesture.signal, this.#listeners.signal]), mine = (next) => next.pointerId === event.pointerId;
    el4.addEventListener("pointermove", (next) => mine(next) && add(next), { signal }), el4.addEventListener(
      "pointercancel",
      (next) => {
        mine(next) && (gesture.abort(), line.remove());
      },
      { signal }
    ), el4.addEventListener(
      "pointerup",
      (next) => {
        if (!mine(next)) return;
        add(next), gesture.abort();
        let stroke = {
          tool: tool2.tool,
          samples,
          pen: { color: tool2.color, width: tool2.width }
        };
        this.deliver ? (line.remove(), this.deliver(stroke)) : this.#strokes.push(stroke);
      },
      { signal }
    ), el4.setPointerCapture?.(event.pointerId), add(event);
  }
  /** A line drawing the stroke as it is made, until the surface takes it over. */
  #line(tool2) {
    let doc = this.#view.doc;
    this.#preview || (this.#preview = doc.createElementNS(SVG, "svg"), this.#preview.setAttribute("aria-hidden", "true"), this.#preview.style.cssText = "position:absolute;left:0;top:0;width:100%;height:100%;pointer-events:none;overflow:visible", this.#view.view.append(this.#preview));
    let line = doc.createElementNS(SVG, "polyline");
    return line.setAttribute("fill", "none"), line.setAttribute("stroke", tool2.color), line.setAttribute("stroke-width", String(tool2.width * (this.#view.zoom() / 100))), line.setAttribute("stroke-linecap", "round"), line.setAttribute("stroke-linejoin", "round"), this.#preview.append(line), line;
  }
  /** The strokes recorded so far, emptied (their preview goes with them). */
  take() {
    return this.#preview?.remove(), this.#preview = void 0, this.#strokes.splice(0);
  }
  destroy() {
    this.#listeners.abort(), this.take();
  }
};

// src/xlsx/grid/ink-wiring.ts
function wireGridInk(view) {
  let layer, loading3, tool2, ruler = false, destroyed = false, early = new EarlyInk(view), report3 = (cause) => view.ctx.toast(cause instanceof Error ? cause.message : String(cause), "error"), load = () => loading3 ??= Promise.all([
    import('./ink-layer-4XZUBEQZ.js'),
    import('./tools-HIRMIPUH.js').then((tools) => tools.loadTools())
  ]).then(
    ([{ InkLayer }]) => {
      if (destroyed) throw new Error("The grid was destroyed.");
      let built = new InkLayer(view);
      layer = built, built.setRuler(ruler), built.setTool(tool2);
      for (let stroke of early.take()) built.stroke(stroke, stroke.pen);
      return early.deliver = (stroke) => built.stroke(stroke, stroke.pen), built;
    },
    (cause) => {
      throw loading3 = void 0, cause;
    }
  ), start = () => {
    load().catch((cause) => !destroyed && report3(cause));
  };
  return {
    ink: {
      setRuler(on) {
        ruler = on, layer?.setRuler(on);
      },
      setTool(next) {
        tool2 = next, layer ? layer.setTool(next) : (next || ruler) && start();
      },
      hasSelection: () => layer?.hasSelection() ?? false,
      inkToShape: async () => (await load()).inkToShape(),
      replay: () => {
        load().then(
          (built) => built.replay(),
          (cause) => report3(cause)
        );
      },
      replaying: () => layer?.replaying() ?? false
    },
    inking(event) {
      return tool2 === void 0 || view.ctx.readOnly() ? false : (layer || (early.press(event, tool2), start()), true);
    },
    destroy() {
      destroyed = true, early.destroy(), layer?.destroy();
    }
  };
}

// src/xlsx/grid/alert.ts
var BUTTONS = {
  stop: [
    ["retry", "Retry"],
    ["cancel", "Cancel"]
  ],
  warning: [
    ["yes", "Yes"],
    ["no", "No"],
    ["cancel", "Cancel"]
  ],
  information: [
    ["ok", "OK"],
    ["cancel", "Cancel"]
  ]
};
function showValidationAlert(ctx, style2, message, title) {
  let doc = ctx.host.ownerDocument, backdrop = h(doc, "div", "xg-alert-backdrop");
  backdrop.style.cssText = "position:fixed;inset:0;z-index:1000;display:flex;align-items:center;justify-content:center;background:rgba(0,0,0,.08)";
  let box = h(doc, "div", "xg-popup xg-alert", { role: "alertdialog", "aria-modal": "true" });
  box.style.position = "relative";
  let heading2 = h(doc, "h3");
  heading2.textContent = title || ctx.t("Microsoft Excel");
  let text3 = h(doc, "p"), prompt = style2 === "warning" ? `

${ctx.t("Continue?")}` : "";
  text3.textContent = `${ctx.t(message)}${prompt}`;
  let actions = h(doc, "div", "xg-actions");
  return box.append(heading2, text3, actions), backdrop.append(box), ctx.root.append(backdrop), box.setAttribute("aria-label", heading2.textContent), new Promise((resolve) => {
    let done = (answer) => {
      backdrop.remove(), resolve(answer);
    };
    for (let [answer, label] of BUTTONS[style2]) {
      let button5 = h(doc, "button", "", { type: "button", "data-answer": answer });
      button5.textContent = ctx.t(label), button5.addEventListener("click", () => done(answer)), actions.append(button5);
    }
    box.addEventListener("keydown", (event) => {
      event.stopPropagation(), event.key === "Escape" && done("cancel");
    }), actions.querySelector("button")?.focus();
  });
}

// src/xlsx/grid/alert-route.ts
var routes = /* @__PURE__ */ new WeakMap();
function routeValidationAlerts(ctx, current) {
  routes.set(ctx, current);
}
function requestValidationAlert(ctx, query) {
  let route = routes.get(ctx);
  if (!route) return showValidationAlert(ctx, query.style, query.message, query.title);
  let open = route();
  return open ? new Promise((resolve) => {
    let settled = false, answer = (value) => () => {
      settled || (settled = true, resolve(value));
    }, base = {
      ref: query.ref,
      sheet: query.sheet,
      sheetName: query.sheetName,
      value: query.value,
      title: query.title ?? "",
      message: query.message,
      cancel: answer("cancel")
    }, request = query.style === "stop" ? { ...base, style: "stop", retry: answer("retry") } : query.style === "warning" ? { ...base, style: "warning", accept: answer("yes"), retry: answer("no") } : { ...base, style: "information", accept: answer("ok") };
    try {
      open(request);
    } catch {
      answer("retry")();
    }
  }) : "retry";
}
function createFormulaField(doc, className, label, r1c1Base2) {
  let root = h(doc, "div", `xg-field ${className}`), backdrop = h(doc, "div", "xg-field-backdrop", { "aria-hidden": "true" }), input = h(doc, "textarea", "xg-field-input", {
    spellcheck: "false",
    autocomplete: "off",
    autocapitalize: "off",
    "aria-label": label,
    rows: "1"
  });
  input.wrap = "soft", root.append(backdrop, input);
  let refs = [], refresh = () => {
    let text3 = input.value, formula = isFormulaText(text3);
    if (root.classList.toggle("xg-formula", formula), refs = formula ? coloredReferences(text3, r1c1Base2?.()) : [], backdrop.replaceChildren(), formula) {
      let at = 0;
      for (let ref of refs) {
        ref.start > at && backdrop.append(doc.createTextNode(text3.slice(at, ref.start)));
        let span = h(doc, "span", "xg-ref");
        span.style.color = ref.color, span.textContent = text3.slice(ref.start, ref.end), backdrop.append(span), at = ref.end;
      }
      backdrop.append(doc.createTextNode(`${text3.slice(at)}\u200B`));
    }
    return backdrop.scrollTop = input.scrollTop, backdrop.scrollLeft = input.scrollLeft, refs;
  };
  return input.addEventListener("input", () => {
    if (isFormulaText(input.value)) {
      let base = r1c1Base2?.();
      prepareFormula(base ? formulaFromR1C1(input.value, base) : input.value);
    }
    refresh();
  }), input.addEventListener("scroll", () => {
    backdrop.scrollTop = input.scrollTop, backdrop.scrollLeft = input.scrollLeft;
  }), {
    root,
    input,
    setText(text3, caret = text3.length) {
      input.value !== text3 && (input.value = text3);
      try {
        input.setSelectionRange(caret, caret);
      } catch {
      }
      refresh();
    },
    refresh,
    references: () => refs
  };
}
var CSS = `
.xg-assist{position:fixed;inset:auto;margin:0;padding:0;border:0;background:none;overflow:visible;z-index:60;font:var(--office-font-size-sm,12px)/var(--office-line-height,1.4) var(--xve-font, var(--office-font, system-ui, sans-serif));color:var(--xve-foreground, var(--office-foreground, #252423))}
.xg-assist[hidden]{display:none}
.xg-assist-list{position:relative;background:var(--xve-popover, var(--office-popover, #fff));border:1px solid var(--xve-border, var(--office-border, #c8c6c4));box-shadow:0 4px 12px rgba(0,0,0,.16);min-width:180px;max-height:240px;overflow:auto;margin:0;padding:2px 0;list-style:none}
.xg-assist-option{padding:2px 8px;cursor:default;white-space:nowrap}
.xg-assist-option[aria-selected="true"]{background:var(--xve-accent, var(--office-selected, #e1dfdd))}
.xg-assist-desc{background:var(--xve-popover, var(--office-popover, #fff));border:1px solid var(--xve-border, var(--office-border, #c8c6c4));border-top:0;padding:4px 8px;max-width:320px;white-space:normal;color:var(--xve-muted-foreground, var(--office-muted-foreground, #605e5c))}
.xg-assist-tip{background:var(--xve-popover, var(--office-popover, #fff));border:1px solid var(--xve-border, var(--office-border, #c8c6c4));box-shadow:0 2px 6px rgba(0,0,0,.12);padding:2px 6px;white-space:nowrap}
.xg-assist-name{color:var(--xve-primary, var(--office-accent, #0f6cbd));text-decoration:underline}
.xg-assist-param-active{font-weight:700}
@media (forced-colors:active){.xg-assist-option[aria-selected="true"]{forced-color-adjust:none;background:Highlight;color:HighlightText}}
`;
function revealInList(list, option) {
  let top = option.offsetTop, bottom = top + option.offsetHeight;
  (top < list.scrollTop || bottom > list.scrollTop + list.clientHeight) && centreInList(list, option);
}
var styleRoot = (container) => {
  let root = container.getRootNode();
  return typeof ShadowRoot < "u" && root instanceof ShadowRoot ? root : container;
};
function createFunctionAssist(doc, container, t, catalog = FUNCTION_CATALOG) {
  ensureStyle(styleRoot(container), "xg-assist", CSS);
  let root = h(doc, "div", "xg-assist");
  root.hidden = true;
  let list = h(doc, "ul", "xg-assist-list", { role: "listbox", "aria-label": t("Functions") }), desc = h(doc, "div", "xg-assist-desc"), tip = h(doc, "div", "xg-assist-tip", { role: "tooltip" });
  container.append(root);
  let matches = [], selected2 = 0, token, lastField, anchor = { left: 0, top: 0, bottom: 0 }, close = () => {
    matches = [], token = void 0, hideFromTopLayer(root), root.hidden = true, root.replaceChildren();
  }, place2 = () => {
    root.hidden = false, showInTopLayer(root);
    let view = doc.defaultView, width = view?.innerWidth ?? 1024, height = view?.innerHeight ?? 768, w = root.offsetWidth, h2 = root.offsetHeight;
    root.style.left = `${Math.max(4, Math.min(anchor.left, width - w - 4))}px`;
    let below = anchor.bottom + 2, flip = h2 > 0 && below + h2 > height - 4 && anchor.top - 2 - h2 >= 4;
    root.style.top = `${flip ? anchor.top - 2 - h2 : below}px`;
  }, renderList = () => {
    list.replaceChildren(), matches.forEach((info, index) => {
      let option2 = h(doc, "li", "xg-assist-option", {
        role: "option",
        "aria-selected": String(index === selected2)
      });
      option2.dataset.name = info.name, option2.textContent = info.name, option2.addEventListener("mousedown", (event) => {
        event.preventDefault(), selected2 = index, lastField && accept(lastField);
      }), list.append(option2);
    }), desc.textContent = matches[selected2]?.description ?? "", root.replaceChildren(list, desc), place2();
    let option = list.children[selected2];
    option && revealInList(list, option);
  }, renderTip = (info, argIndex) => {
    let { name, params } = syntaxParams(info.syntax), active2 = activeParam(params, argIndex);
    tip.replaceChildren();
    let nameSpan = h(doc, "span", "xg-assist-name");
    nameSpan.textContent = name || info.name, tip.append(nameSpan, doc.createTextNode("(")), params.forEach((param, index) => {
      index > 0 && tip.append(doc.createTextNode(", "));
      let span = h(
        doc,
        "span",
        index === active2 ? "xg-assist-param xg-assist-param-active" : "xg-assist-param"
      );
      span.textContent = param, tip.append(span);
    }), tip.append(doc.createTextNode(")")), root.replaceChildren(tip), place2();
  }, accept = (field2) => {
    let info = matches[selected2];
    if (!info || !token) return;
    let next = splice(
      field2.input.value,
      token.start,
      field2.input.selectionEnd ?? field2.input.value.length,
      `${info.name}(`
    );
    close(), field2.setText(next.text, next.caret), field2.input.dispatchEvent(new Event("input", { bubbles: true }));
  };
  return {
    update(field2, at) {
      lastField = field2, anchor = at;
      let text3 = field2.input.value, caret = field2.input.selectionEnd ?? text3.length;
      token = nameAtCaret(text3, caret);
      let found = token ? functionMatches(token.prefix, 12, catalog) : [];
      if (found.length) {
        let previous = matches[selected2]?.name;
        matches = found;
        let keep = previous ? found.findIndex((m) => m.name === previous) : -1;
        selected2 = keep >= 0 ? keep : 0, renderList();
        return;
      }
      matches = [];
      let call = callAtCaret(text3, caret), info = call ? catalog.find((entry) => entry.name === call.name) : void 0;
      if (call && info) {
        renderTip(info, call.argIndex);
        return;
      }
      close();
    },
    handleKey(event, field2) {
      if (root.hidden) return false;
      if (!matches.length)
        return event.key === "Escape" ? (close(), true) : false;
      if (event.key === "ArrowDown" || event.key === "ArrowUp") {
        let step2 = event.key === "ArrowDown" ? 1 : -1;
        selected2 = (selected2 + step2 + matches.length) % matches.length, renderList();
      } else if (event.key === "Tab" || event.key === "Enter" && !event.altKey)
        accept(field2);
      else if (event.key === "Escape")
        close();
      else return false;
      return event.preventDefault(), event.stopPropagation(), true;
    },
    close,
    isOpen: () => !root.hidden,
    destroy() {
      close(), root.remove();
    }
  };
}
var PointMode = class {
  #ref;
  #view;
  #editor;
  constructor(view, editor) {
    this.#view = view, this.#editor = editor;
  }
  reset() {
    this.#ref = void 0;
  }
  get active() {
    return this.#ref !== void 0;
  }
  /** True when a pointed reference would be inserted (or replace the current one). */
  canPoint() {
    let state = this.#editor.bridge.state();
    return !state.editing || !isFormulaText(state.text) || state.sheet !== this.#view.sheetIndex() ? false : this.#ref && state.caret === this.#ref.end ? true : acceptsReference(state.text, state.caret);
  }
  #write(anchor, at) {
    let state = this.#editor.bridge.state(), a1 = anchor.row === at.row && anchor.col === at.col ? formatAddress(at) : formatRange(spanRange(anchor, at)), ref = state.r1c1 ? formulaToR1C1(a1, state.address) : a1, start = this.#ref && state.caret === this.#ref.end ? this.#ref.start : state.caret, end = this.#ref && state.caret === this.#ref.end ? this.#ref.end : state.caret, next = splice(state.text, start, end, ref);
    this.#ref = { start, end: next.caret, anchor, at }, this.#editor.setText(next.text, next.caret), this.#editor.setMode("point"), this.#view.reveal(at.row, at.col);
  }
  /** Arrow key in point mode; Shift extends the pointed range. */
  move(key, extend) {
    if (!this.canPoint()) return false;
    let sheet = this.#view.sheet();
    if (!sheet) return false;
    let state = this.#editor.bridge.state(), base = this.#ref?.at ?? state.address, at = navigate(sheet, base, key, 20), anchor = extend ? this.#ref?.anchor ?? base : at;
    return this.#write(anchor, at), true;
  }
  /** Mouse pointing: `anchor` where the press started, `at` where the pointer is. */
  pointRange(anchor, at) {
    return this.canPoint() ? (this.#write(anchor, at), true) : false;
  }
};

// src/xlsx/grid/cell-editor.ts
var MAX_FILL_CELLS = 2e4, CellEditor = class {
  host;
  field;
  assist;
  bridge;
  point;
  #view;
  #afterCommit;
  #pending = false;
  #initialText = "";
  #detach;
  constructor(view, afterCommit) {
    this.#view = view, this.#afterCommit = afterCommit;
    let { ctx, doc } = view;
    this.bridge = editBridge(ctx), this.host = h(doc, "div", "xg-editor-host"), this.field = createFormulaField(doc, "xg-cell-field", ctx.t("Cell editor"), () => {
      let state = this.bridge.state();
      return state.r1c1 ? state.address : void 0;
    }), this.field.input.classList.add("xg-sink-input"), this.host.append(this.field.root), view.view.append(this.host), this.assist = createFunctionAssist(doc, view.view, ctx.t), this.point = new PointMode(view, this), this.#detach = this.bridge.attach(this), this.field.input.addEventListener("input", () => this.#onInput()), this.field.input.addEventListener("compositionstart", () => {
      this.editing || this.begin({ mode: "enter", text: "" });
    }), view.hooks.add(() => this.position());
  }
  get editing() {
    return this.bridge.state().editing;
  }
  focus() {
    let input = this.field.input;
    (input.ownerDocument.activeElement !== input || input.getRootNode().activeElement !== input) && input.focus({ preventScroll: true });
  }
  #onInput() {
    let input = this.field.input;
    if (!this.editing) {
      let text3 = input.value;
      if (!text3 || this.#view.ctx.readOnly()) {
        input.value = "";
        return;
      }
      this.begin({ mode: "enter", text: text3, caret: input.selectionEnd ?? text3.length });
      return;
    }
    this.point.reset(), this.bridge.update(input.value, input.selectionEnd ?? input.value.length, "cell"), this.#refreshAssist();
  }
  begin(options) {
    let { ctx } = this.#view, session = ctx.session(), workbook = ctx.workbook();
    if (ctx.readOnly() || !session || !workbook || this.#pending) return false;
    if (this.editing)
      return options.source === "bar" && this.bridge.set({ source: "bar" }, "grid"), true;
    let sheet = ctx.activeSheet(), active2 = ctx.selection.get().active, worksheet = this.#view.sheet(), at = { ...(worksheet && mergeAt(worksheet, active2.row, active2.col))?.start ?? active2 }, mode = options.mode ?? "edit";
    this.#initialText = mode === "enter" ? "" : cellInputText(workbook, sheet, at.row, at.col);
    let text3 = options.text ?? this.#initialText, caret = Math.min(options.caret ?? text3.length, text3.length), source = options.source ?? "cell";
    return this.host.classList.add("xg-editing"), this.bridge.set(
      {
        editing: true,
        mode,
        text: text3,
        caret,
        source,
        sheet,
        address: at,
        r1c1: workbook.refMode === "R1C1"
      },
      "grid"
    ), this.field.setText(text3, caret), source === "cell" && this.focus(), this.#refresh(), ctx.requestRender(), true;
  }
  changed(source) {
    if (source === "bar") {
      let { text: text3, caret } = this.bridge.state();
      this.field.setText(text3, caret), this.point.reset();
    }
    this.#refresh();
  }
  /** Writes text and caret from the grid side (point mode, F4) and tells the formula bar. */
  setText(text3, caret) {
    this.field.setText(text3, caret), this.bridge.update(text3, caret, "cell"), this.bridge.set({ source: "cell" }, "cell"), this.#refresh();
  }
  setMode(mode) {
    this.bridge.set({ mode }, "grid"), this.#view.ctx.requestRender();
  }
  commit(move, allSelected) {
    let state = this.bridge.state(), { ctx } = this.#view, session = ctx.session();
    if (!state.editing || !session || this.#pending) return false;
    let text3 = correctCellInput(closeParens(state.text), this.#initialText, excelProofing(ctx), {
      date1904: session.workbook.date1904
    });
    if (!isFormulaText(text3) && !allSelected) {
      let parsed = parseCellInput(text3, { date1904: session.workbook.date1904 }), result = session.validate(
        state.sheet,
        state.address.row,
        state.address.col,
        parsed.value
      );
      if (!result.ok) {
        this.#pending = true, ctx.emit("validation-error", {
          message: ctx.t(result.message),
          ...result.title ? { title: result.title } : {},
          ref: formatAddress(state.address),
          style: result.style
        });
        let settle = (answer2) => {
          this.#pending = false, answer2 === "yes" || answer2 === "ok" ? this.#apply(text3, move, false) : answer2 === "cancel" ? this.cancel() : this.focus();
        }, answer = requestValidationAlert(ctx, {
          style: result.style,
          message: result.message,
          title: result.title,
          ref: formatAddress(state.address),
          sheet: state.sheet,
          sheetName: session.workbook.sheets[state.sheet]?.name ?? "",
          value: text3
        });
        return typeof answer == "string" ? settle(answer) : answer.then(settle), false;
      }
    }
    return this.#apply(text3, move, allSelected), true;
  }
  #apply(text3, move, allSelected) {
    let state = this.bridge.state(), session = this.#view.ctx.session();
    if (this.end(), !session) return;
    let { sheet, address } = state;
    try {
      if (allSelected)
        fillSelection(
          session,
          sheet,
          address,
          this.#view.ctx.selection.get().ranges,
          text3,
          state.r1c1
        );
      else {
        let input = state.r1c1 && isFormulaText(text3) ? formulaFromR1C1(text3, address) : text3;
        session.setCellInput(sheet, address.row, address.col, input);
      }
    } catch (error) {
      this.#view.ctx.toast(
        this.#view.ctx.t(error instanceof Error ? error.message : String(error)),
        "error"
      );
    }
    this.#afterCommit(move);
  }
  cancel() {
    this.editing && (this.end(), this.focus());
  }
  /** Leaves edit mode without writing. */
  end() {
    this.host.classList.remove("xg-editing"), this.field.setText("", 0), updateCellSpellcheck(this.field.input, this.#view.ctx, false), this.point.reset(), this.assist.close(), this.#view.overlay.references = void 0, this.bridge.set({ editing: false, mode: "ready", text: "", caret: 0, source: "cell" }, "grid"), this.focus(), this.#view.ctx.requestRender(), this.#view.schedule();
  }
  #refresh() {
    this.#updateReferences(), this.position();
  }
  #refreshAssist() {
    let box = this.host.getBoundingClientRect();
    this.assist.update(this.field, { left: box.left, top: box.top, bottom: box.bottom });
  }
  #updateReferences() {
    let view = this.#view, sheet = view.sheet(), state = this.bridge.state();
    if (!state.editing || !sheet || state.sheet !== view.sheetIndex()) {
      view.overlay.references = void 0, view.schedule();
      return;
    }
    let refs = [];
    for (let ref of this.field.references()) {
      let target52 = referenceTarget(ref.text, state.r1c1 ? state.address : void 0);
      target52 && (target52.sheet !== void 0 && target52.sheet.toLowerCase() !== sheet.name.toLowerCase() || refs.push({ range: target52.range, color: ref.color }));
    }
    view.overlay.references = refs.length ? refs : void 0, view.schedule();
  }
  /** Keeps the editor over its cell, growing right and down with its text like Excel. */
  position() {
    let view = this.#view, state = this.bridge.state();
    updateCellSpellcheck(this.field.input, view.ctx, state.editing && !view.ctx.readOnly());
    let g = view.geometry;
    if (!g) return;
    let at = state.editing ? state.address : view.ctx.selection.get().active, worksheet = view.sheet(), range2 = state.editing ? (worksheet && mergeAt(worksheet, at.row, at.col)) ?? { start: at, end: at } : view.activeRange(), box = g.rangeBox(range2);
    if (!state.editing || state.sheet !== view.sheetIndex()) {
      place(this.host, Math.max(0, box.x), Math.max(0, box.y), 1, 1);
      return;
    }
    let cell = view.cellViewAt(at.row, at.col), zoom = view.metrics.zoom, font = cell ? cssFont(cell.font, zoom) : `${Math.round(14.67 * (zoom / 100))}px "Calibri", "Carlito", sans-serif`;
    this.host.style.font = font;
    let lines = state.text.split(`
`), widest = Math.max(...lines.map((line) => view.measurer.measure(line, font))), lineH = Math.ceil((cell?.font.sizePx ?? 14.67) * (zoom / 100) * 1.25), w = Math.min(Math.max(box.w + 1, widest + 12), Math.max(box.w + 1, g.width - box.x - 2)), hgt = Math.max(box.h + 1, lines.length * lineH + 4);
    place(this.host, box.x - 1, box.y - 1, w, hgt);
  }
  describe() {
    let state = this.bridge.state();
    return formatAddress(state.address);
  }
  destroy() {
    this.#detach(), this.assist.destroy(), this.host.remove();
  }
};
function fillSelection(session, sheet, origin, ranges, text3, r1c1 = false) {
  session.batch("Typing", () => {
    let count = 0;
    for (let range2 of ranges)
      for (let r = range2.start.row; r <= range2.end.row; r++)
        for (let c = range2.start.col; c <= range2.end.col; c++) {
          if (++count > MAX_FILL_CELLS) return;
          let input = text3;
          if (isFormulaText(text3)) {
            if (r1c1) input = formulaFromR1C1(text3, { row: r, col: c });
            else if (r !== origin.row || c !== origin.col)
              try {
                input = `=${translateFormula(text3.slice(1), r - origin.row, c - origin.col)}`;
              } catch {
                input = text3;
              }
          }
          session.setCellInput(sheet, r, c, input);
        }
  });
}

// src/xlsx/grid/drawing-keys.ts
var NUDGE = {
  ArrowUp: [0, -1],
  ArrowDown: [0, 1],
  ArrowLeft: [-1, 0],
  ArrowRight: [1, 0]
};
function drawingKeyDown(ctx, layer, event) {
  let selection = ctx.selection.get();
  if (selection.drawing === void 0 || event.isComposing) return false;
  let handled = () => (event.preventDefault(), event.stopPropagation(), true);
  if (event.key === "Delete" || event.key === "Backspace") {
    let session = ctx.session();
    return session && !ctx.readOnly() && (ctx.selection.set({ drawing: void 0 }), session.deleteDrawing(selection.sheet, selection.drawing)), handled();
  }
  if (event.key === "Escape")
    return ctx.selection.set({ drawing: void 0 }), handled();
  let step2 = NUDGE[event.key];
  if (step2 && !event.altKey) {
    let by = event.ctrlKey || event.metaKey ? 1 : 4;
    return layer.nudge(step2[0] * by, step2[1] * by), handled();
  }
  return false;
}
var ICON_CLEAR = '<svg viewBox="0 0 16 16" width="14" height="14" aria-hidden="true"><path fill="currentColor" d="M2 2h12l-4.5 5.5V13l-3-1.5V7.5z"/><path stroke="#c42b1c" stroke-width="1.6" d="M9.5 9.5l5 5m0-5l-5 5"/></svg>', LEVELS = [
  ["0", "Years"],
  ["1", "Quarters"],
  ["2", "Months"],
  ["3", "Days"]
];
function timelineOf(workbook, frame, locale = "en") {
  let timeline = workbook?.slicers?.timelines.find((entry) => entry.name === frame.name), cache = workbook?.slicers?.timelineCaches.find((entry) => entry.name === timeline?.cache);
  return workbook && timeline && cache ? { timeline, cache, view: timelineView(cache, timeline, locale) } : void 0;
}
function paintTimeline(node, frame, width, height, ctx, workbook) {
  let doc = node.ownerDocument;
  node.classList.add("xg-timeline");
  let found = timelineOf(workbook, frame, ctx.locale());
  if (!workbook || !found) {
    node.classList.add("xg-obj-unsupported"), node.textContent = ctx.t("{name} (not shown)", { name: "timeline" });
    return;
  }
  let { timeline, cache, view } = found, colors = slicerStyleColors(timeline.style, workbook.theme), geometry = timelineGeometry(timeline, view, width, height);
  node.style.setProperty("--sl-bg", colors.background), node.style.setProperty("--sl-border", colors.border), node.style.setProperty("--sl-head-line", colors.headerBorder), node.style.setProperty("--sl-sel-bg", colors.selectedFill), node.style.setProperty("--sl-sel-line", colors.selectedBorder), node.style.setProperty("--sl-un-bg", colors.unselectedFill), node.style.setProperty("--sl-un-fg", colors.unselectedText), node.style.setProperty("--sl-un-line", colors.unselectedBorder), node.style.setProperty("--sl-hover", colors.hoverFill);
  let caption = timeline.caption ?? timeline.name;
  if (node.setAttribute("role", "group"), node.setAttribute("aria-label", caption), geometry.showHeader) {
    let head = h(doc, "div", "xg-tl-head");
    head.style.height = `${geometry.header.h}px`;
    let title = h(doc, "span", "xg-tl-caption");
    if (title.textContent = caption, head.append(title), timeline.showSelectionLabel !== false) {
      let label = h(doc, "span", "xg-tl-selection", { "aria-live": "polite" });
      label.textContent = view.label || ctx.t("All Periods"), head.append(label);
    }
    if (timeline.showTimeLevel !== false) {
      let level = h(doc, "select", "xg-tl-level", {
        "aria-label": ctx.t("Time Level"),
        "data-timeline-action": "level"
      });
      for (let [value, label] of LEVELS) {
        let option = h(doc, "option");
        option.value = value, option.textContent = ctx.t(label), level.append(option);
      }
      level.value = String(timeline.level), head.append(level);
    }
    let clear = h(doc, "button", "xg-sl-tool", {
      type: "button",
      "data-timeline-action": "clear",
      "aria-label": ctx.t("Clear Filter"),
      title: ctx.t("Clear Filter")
    });
    clear.append(svgNode(doc, ICON_CLEAR)), clear.toggleAttribute("disabled", !cache.selection), head.append(clear), node.append(head);
  }
  let body = h(doc, "div", "xg-tl-body");
  body.style.left = `${geometry.body.x}px`, body.style.top = `${geometry.body.y}px`, body.style.width = `${geometry.body.w}px`, body.style.height = `${geometry.body.h}px`;
  let track = h(doc, "div", "xg-tl-track", {
    "data-cell-width": String(
      TIMELINE_PERIOD_WIDTH[Math.min(3, Math.max(0, timeline.level))] ?? 52
    )
  });
  track.style.width = `${geometry.contentWidth}px`;
  for (let group of geometry.groups) {
    let el4 = h(doc, "div", "xg-tl-group");
    el4.style.left = `${group.x}px`, el4.style.width = `${group.w}px`, el4.style.height = `${TIMELINE_METRICS.groupHeight}px`;
    let text3 = h(doc, "span");
    text3.textContent = group.label, el4.append(text3), track.append(el4);
  }
  for (let cell of geometry.cells) {
    let el4 = h(doc, "button", `xg-tl-cell${cell.selected ? " xg-tl-on" : ""}`, {
      type: "button",
      "data-period": String(cell.index),
      "aria-pressed": String(cell.selected)
    });
    el4.style.left = `${cell.x}px`, el4.style.top = `${cell.y}px`, el4.style.width = `${cell.w}px`, el4.style.height = `${cell.h}px`, el4.textContent = cell.label;
    let period = view.periods[cell.index];
    period && (el4.title = period.first === period.last ? period.first : `${period.first} - ${period.last}`), track.append(el4);
  }
  body.append(track), node.append(body), body.scrollLeft = geometry.scrollLeft;
}
function periodAt(track, clientX) {
  let width = Number(track.dataset.cellWidth) || 52;
  return Math.floor((clientX - track.getBoundingClientRect().left) / width);
}
var ICON_MULTI = '<svg viewBox="0 0 16 16" width="14" height="14" aria-hidden="true"><path fill="currentColor" d="M2 3h3v3H2zM7 4h7v1H7zM2 9h3v3H2zM7 10h7v1H7z"/></svg>', ICON_CLEAR2 = '<svg viewBox="0 0 16 16" width="14" height="14" aria-hidden="true"><path fill="currentColor" d="M2 2h12l-4.5 5.5V13l-3-1.5V7.5z"/><path stroke="#c42b1c" stroke-width="1.6" d="M9.5 9.5l5 5m0-5l-5 5"/></svg>';
function slicerOf(workbook, frame) {
  let slicer = workbook?.slicers?.slicers.find((entry) => entry.name === frame.name), cache = workbook?.slicers?.caches.find((entry) => entry.name === slicer?.cache);
  return workbook && slicer && cache ? { slicer, cache, items: slicerItems(workbook, cache) } : void 0;
}
function iconButton(doc, action, label, markup) {
  let button5 = h(doc, "button", "xg-sl-tool", {
    type: "button",
    "data-slicer-action": action,
    "aria-label": label,
    title: label
  });
  return button5.append(svgNode(doc, markup)), button5;
}
function paintSlicer(node, frame, width, height, paint) {
  let { ctx, workbook, state } = paint, doc = node.ownerDocument;
  node.classList.add("xg-slicer");
  let found = slicerOf(workbook, frame);
  if (!workbook || !found) {
    node.classList.add("xg-obj-unsupported"), node.textContent = ctx.t("{name} (not shown)", { name: "slicer" });
    return;
  }
  let { slicer, items: items2 } = found, colors = slicerStyleColors(slicer.style, workbook.theme), geometry = slicerGeometry(slicer, items2, width, height), style2 = node.style;
  style2.setProperty("--sl-bg", colors.background), style2.setProperty("--sl-border", colors.border), style2.setProperty("--sl-head-bg", colors.headerBackground), style2.setProperty("--sl-head-fg", colors.headerText), style2.setProperty("--sl-head-line", colors.headerBorder), style2.setProperty("--sl-sel-bg", colors.selectedFill), style2.setProperty("--sl-sel-fg", colors.selectedText), style2.setProperty("--sl-sel-line", colors.selectedBorder), style2.setProperty("--sl-un-bg", colors.unselectedFill), style2.setProperty("--sl-un-fg", colors.unselectedText), style2.setProperty("--sl-un-line", colors.unselectedBorder), style2.setProperty("--sl-nd-fg", colors.noDataText), style2.setProperty("--sl-nd-bg", colors.noDataSelectedFill), style2.setProperty("--sl-hover", colors.hoverFill), node.setAttribute("role", "group");
  let caption = slicer.caption ?? slicer.name;
  if (node.setAttribute("aria-label", caption), geometry.showHeader) {
    let head = h(doc, "div", "xg-sl-head");
    head.style.height = `${geometry.header.h}px`;
    let title = h(doc, "span", "xg-sl-caption");
    title.textContent = caption;
    let tools = h(doc, "div", "xg-sl-tools"), multi = iconButton(doc, "multi", ctx.t("Multi-Select"), ICON_MULTI);
    multi.setAttribute("aria-pressed", String(state.multi)), multi.classList.toggle("xg-sl-on", state.multi);
    let filtered = items2.some((item) => !item.selected), clear = iconButton(doc, "clear", ctx.t("Clear Filter"), ICON_CLEAR2);
    clear.toggleAttribute("disabled", !filtered), tools.append(multi, clear), head.append(title, tools), node.append(head);
  }
  let body = h(doc, "div", "xg-sl-body");
  body.style.left = `${geometry.body.x}px`, body.style.top = `${geometry.body.y}px`, body.style.width = `${geometry.body.w}px`, body.style.height = `${geometry.body.h}px`;
  let inner = h(doc, "div", "xg-sl-grid");
  inner.style.height = `${geometry.contentHeight}px`;
  for (let button5 of geometry.buttons) {
    let el4 = h(doc, "button", `xg-sl-item xg-sl-${button5.state}`, {
      type: "button",
      "data-slicer-item": button5.key,
      "aria-pressed": String(button5.state.startsWith("selected"))
    });
    el4.style.left = `${button5.x - geometry.body.x}px`, el4.style.top = `${button5.y - geometry.body.y}px`, el4.style.width = `${button5.w}px`, el4.style.height = `${button5.h}px`, el4.textContent = button5.label, el4.title = button5.label, inner.append(el4);
  }
  body.append(inner), node.append(body);
}
function slicerClickResult(items2, key, event, state) {
  let mode = event.shiftKey ? "range" : event.ctrlKey || event.metaKey || state.multi ? "toggle" : "single";
  return selectionAfterClick(items2, key, mode, state.anchor);
}
function macroButton(view, node, drawing, name, label, member) {
  let workbook = view.workbook(), sheet = view.sheet(), button5 = h(view.doc, "button", "xg-macro-button", { type: "button", "aria-label": label });
  return button5.addEventListener("click", (event) => {
    event.stopPropagation(), !(!event.isTrusted || event.ctrlKey || event.shiftKey || event.metaKey || event.altKey || !button5.isConnected || node.classList.contains("xg-obj-sel") || !workbook || workbook !== view.workbook() || !sheet || sheet !== view.sheet() || view.ctx.readOnly() || view.ctx.collaborationActive?.() || view.ctx.host.hasAttribute("disable-macros") || sheet.drawings[Number(node.dataset.index)] !== drawing || name !== null && name !== (member ? groupDrawingMacros(drawing).get(member) : drawingMacro(drawing))) && (!name || !view.ctx.runAssignedMacro?.(name)) && view.ctx.toast(
      view.ctx.t(
        drawing.kind === "formControl" ? "The macro assigned to this button is unavailable." : "The macro assigned to this drawing is unavailable."
      ),
      "warning"
    );
  }), button5;
}
function paintDrawingMacro(view, node, drawing, name, target52) {
  let label = view.ctx.t("Run macro {name}", { name }), button5 = macroButton(view, node, drawing, name, label, target52?.member);
  return button5.title = label, button5.classList.add("xg-drawing-action"), button5.addEventListener("dblclick", (event) => event.stopPropagation()), node.setAttribute("role", "group"), target52 ? target52.slot.append(button5) : node.insertBefore(button5, node.querySelector(":scope > .xg-pivot-chart-buttons")), button5;
}

// src/xlsx/grid/shape-equations.ts
var previews = /* @__PURE__ */ new WeakMap();
function mountShapeEquations(svg, data, label) {
  let doc = svg.ownerDocument;
  for (let placeholder of svg.querySelectorAll("foreignObject[data-equation-text]")) {
    let item = data[Number(placeholder.getAttribute("data-equation-text"))];
    if (!item) continue;
    let content = doc.createElement("div");
    content.style.fontSize = `${44 / 3 * item.scale}px`, content.style.whiteSpace = "pre-wrap";
    for (let paragraph2 of item.paragraphs) {
      let row2 = doc.createElement("div");
      for (let segment of paragraph2) {
        if (segment.kind === "text") {
          row2.append(segment.text);
          continue;
        }
        let span = doc.createElement("span");
        span.textContent = segment.fallback || label, row2.append(span);
        let omml = segment.omml;
        if (!omml) continue;
        let renderer = import('./equation-render-X3B5HYSJ.js'), cached = previews.get(segment);
        cached?.omml !== omml && (cached = { omml, pending: renderer.then(({ equationPreview }) => equationPreview(omml)) }, previews.set(segment, cached)), Promise.all([cached.pending, renderer]).then(
          ([preview, { renderEquation }]) => {
            let math = preview && renderEquation(doc, preview, false, label);
            math && span.replaceChildren(math);
          },
          () => {
          }
        );
      }
      content.append(row2);
    }
    placeholder.append(content);
  }
}

// src/xlsx/grid/shapes.ts
function paintShape(view, node, shape2, box, idPrefix, member, picture, group) {
  node.classList.add("xg-shape"), node.setAttribute("aria-label", shape2.description || shape2.name || "");
  let equations = [], actions = group ? [...groupDrawingMacros(group)] : [], svg = svgNode(
    view.doc,
    shapeSvg(shape2, box.w, box.h, {
      theme: view.workbook()?.theme,
      scale: view.zoom() / 100,
      idPrefix,
      equations,
      ...actions.length && { actionSlots: new Map(actions.map(([shape3], i) => [shape3, i])) },
      ...member ? { member } : {},
      ...picture ? { picture } : {}
    })
  );
  if (node.setAttribute("role", equations.length ? "group" : "img"), group && actions.length) {
    svg.removeAttribute("role"), svg.removeAttribute("aria-label");
    let win = viewOf(svg);
    win && svg instanceof win.SVGElement && (svg.style.pointerEvents = "visiblePainted");
    for (let slot of svg.querySelectorAll(
      "foreignObject[data-drawing-action]"
    )) {
      let action = actions[Number(slot.dataset.drawingAction)];
      action && paintDrawingMacro(view, node, group, action[1], { member: action[0], slot });
    }
  }
  if (equations.length && (svg.removeAttribute("role"), svg.removeAttribute("aria-label"), mountShapeEquations(svg, equations, view.ctx.t("Equation")), shape2.kind === "group")) {
    let paths2 = new Map(
      shapeEquationTargets(shape2).map(({ shape: box2, path }) => [box2.equationParagraphs, path])
    );
    for (let slot of svg.querySelectorAll(
      "foreignObject[data-equation-text]"
    )) {
      let item = equations[Number(slot.dataset.equationText)], path = item && paths2.get(item.paragraphs);
      path && (slot.dataset.equationPath = path.join("."), slot.style.pointerEvents = "auto");
    }
  }
  node.append(svg);
}
function paintFormControl(view, node, control, box, open, preview) {
  let workbook = view.workbook(), sheet = view.sheet();
  if (node.classList.add("xg-formcontrol"), node.dataset.controlType = control.controlType, !workbook || !sheet) return;
  if (control.activeX) {
    node.dataset.controlType = "activex", node.setAttribute("role", "img");
    let name = control.caption || control.name || "ActiveX";
    node.setAttribute("aria-label", name), node.title = view.ctx.t("{name}: ActiveX controls do not run in this editor.", { name });
    let href = control.preview && preview?.(control.preview.partName);
    href ? node.append(svgNode(view.doc, controlPreviewSvg(control, href, box.w, box.h))) : (node.classList.add("xg-obj-unsupported"), node.textContent = name);
    return;
  }
  let controls = sheet.drawings.filter((d) => d.kind === "formControl"), index = view.sheetIndex(), { state } = controlStateIn(workbook, index, controls, control), items2 = controlListItems(workbook, index, control), markup = formControlSvg(control, state, box.w, box.h, {
    items: items2,
    scale: view.zoom() / 100
  });
  if (!markup) {
    node.classList.add("xg-obj-unsupported"), node.textContent = control.name ?? control.controlType;
    return;
  }
  let svg = svgNode(view.doc, markup);
  if (control.controlType === "button" && control.assignedMacro !== void 0) {
    let button5 = macroButton(
      view,
      node,
      control,
      control.assignedMacro,
      control.caption || control.name || control.controlType
    );
    svg.setAttribute("aria-hidden", "true"), button5.append(svg), node.append(button5);
  } else node.append(svg);
  if (node.setAttribute("role", "group"), node.setAttribute("aria-label", control.caption ?? control.name ?? control.controlType), open && control.controlType === "dropdown") {
    let list = h(view.doc, "div", "xg-fc-pop");
    list.style.top = `${box.h}px`, list.style.width = `${box.w}px`, items2.forEach((item, i) => {
      let row2 = h(view.doc, "div", "xg-fc-item");
      row2.dataset.controlPart = "item", row2.dataset.controlIndex = String(i + 1), row2.textContent = item, state.selected === i + 1 && row2.classList.add("xg-fc-on"), list.append(row2);
    }), node.append(list);
  }
}
function pressFormControl(view, event, control, node, hooks) {
  if (control.controlType === "button" && !control.activeX && control.assignedMacro !== void 0)
    return hooks.toggleOpen(false), true;
  let part = event.target.closest("[data-control-part]"), name = part?.dataset.controlPart;
  if (!part || !name)
    return hooks.toggleOpen(false), false;
  let workbook = view.workbook(), sheet = view.sheet(), session = view.ctx.session();
  if (!workbook || !sheet || !session || view.ctx.readOnly()) return true;
  let controls = sheet.drawings.filter((d) => d.kind === "formControl"), sheetIndex = view.sheetIndex(), resolved = controlStateIn(workbook, sheetIndex, controls, control), target52 = controlLinkCell(workbook, sheetIndex, resolved.link), write = (action) => {
    let value = applyControlAction(
      control,
      controlStateIn(workbook, sheetIndex, controls, control).state,
      action,
      resolved.radioIndex
    );
    if (!(value === void 0 || !target52))
      try {
        session.setCellValue(target52.sheet, target52.row, target52.col, value);
      } catch (error) {
        view.ctx.toast(view.ctx.t(error instanceof Error ? error.message : String(error)), "warning");
      }
  };
  if (name === "drop")
    return hooks.toggleOpen(!hooks.isOpen()), true;
  if (hooks.toggleOpen(false), name === "toggle") write({ type: "toggle" });
  else if (name === "item") write({ type: "select", index: Number(part.dataset.controlIndex) });
  else if (name === "step-up" || name === "step-down")
    write({ type: "step", delta: name === "step-up" ? 1 : -1 });
  else if (name === "track" || name === "thumb") {
    let svg = node.querySelector("svg"), track = node.querySelector('[data-control-part="track"]'), thumb = node.querySelector('[data-control-part="thumb"]');
    if (!svg || !track || !thumb) return true;
    let horizontal = control.horizontal ?? node.clientWidth >= node.clientHeight, rect = svg.getBoundingClientRect(), zoom = view.zoom() / 100, trackBox = track.getBBox(), thumbBox = thumb.getBBox(), span = (horizontal ? trackBox.width - thumbBox.width : trackBox.height - thumbBox.height) * zoom || 1, coordinate = (e) => horizontal ? e.clientX - rect.left : e.clientY - rect.top;
    if (name === "track") {
      let thumbStart = (horizontal ? thumbBox.x : thumbBox.y) * zoom;
      write({ type: "page", direction: coordinate(event) > thumbStart ? 1 : -1 });
    } else {
      let grabOffset = coordinate(event) - (horizontal ? thumbBox.x : thumbBox.y) * zoom, origin = (horizontal ? trackBox.x : trackBox.y) * zoom;
      trackPointerGesture(node, event.pointerId, {
        move: (e) => {
          let fraction = (coordinate(e) - grabOffset - origin) / span;
          write({ type: "set", value: controlValueAtFraction(control, fraction) }), hooks.refresh();
        },
        commit: () => {
        },
        cancel: () => {
        }
      });
    }
  }
  return true;
}
var serial = 0;
function pictureNeedsStyleSvg(picture) {
  return !!(picture.frameEffects?.some((effect) => effect.kind !== "outerShadow") || picture.line?.compound && picture.line.compound !== "sng" || !picture.line?.compound && picture.style?.line?.idx || !picture.hasExplicitEffects && picture.style?.effect?.idx);
}
function pictureStyleMarkup(picture, box, scale, theme) {
  if (pictureNeedsStyleSvg(picture))
    return currentXlsxShapePaintKit()?.pictureStyleSvg(
      picture,
      box,
      scale,
      theme,
      `xpic${++serial}-`
    );
}
function pictureArt(doc, picture, url, box) {
  let svg = pictureSvg(
    doc,
    {
      kind: "picture",
      ...picture.crop ? { crop: picture.crop } : {},
      ...picture.effects ? { effects: picture.effects } : {},
      ...picture.layout ? { layout: picture.layout } : {}
    },
    url,
    box.w,
    box.h
  );
  return svg.setAttribute("aria-hidden", "true"), svg.style.width = `${box.w}px`, svg.style.height = `${box.h}px`, svg;
}
function paintPictureFrame(node, picture, box, scale, theme) {
  let doc = node.ownerDocument, style2 = pictureStyleMarkup(picture, box, scale, theme);
  if (style2) {
    let svg = svgNode(doc, `<svg style="overflow:visible" aria-hidden="true">${style2}</svg>`);
    return svg.setAttribute("width", String(Number.isFinite(box.w) ? box.w : 0)), svg.setAttribute("height", String(Number.isFinite(box.h) ? box.h : 0)), node.append(svg), svg.querySelector("[data-picture-art]");
  }
  let path = pictureFramePath(picture, box.w, box.h), surface = h(doc, "div");
  Object.assign(surface.style, { position: "absolute", inset: "0", overflow: "hidden" }), path && (surface.style.clipPath = `path("${path}")`), node.append(surface);
  let outer = shapeShadow(picture, theme);
  if (outer) {
    let scheme = drawingSchemeColors(theme), shadow3 = resolveDrawingOuterShadow(outer, { scheme: (name) => scheme[name] });
    if (shadow3) {
      let color = `color-mix(in srgb, ${shadow3.color} ${shadow3.opacity * 100}%, transparent)`, offset = `${shadow3.dx * scale}px ${shadow3.dy * scale}px`;
      path ? node.style.filter = `drop-shadow(${offset} ${shadow3.blur * scale / 2}px ${color})` : node.style.boxShadow = `${offset} ${shadow3.blur * scale}px ${color}`;
    }
  }
  let { stroke, width, dash } = shapeStroke(picture, scale, theme);
  if (stroke === "none") return surface;
  if (path) {
    let ns = "http://www.w3.org/2000/svg", border = doc.createElementNS(ns, "svg");
    border.setAttribute("width", String(box.w)), border.setAttribute("height", String(box.h)), border.setAttribute("aria-hidden", "true"), Object.assign(border.style, {
      position: "absolute",
      inset: "0",
      pointerEvents: "none",
      overflow: "visible"
    });
    let outline = doc.createElementNS(ns, "path");
    outline.setAttribute("d", path), outline.setAttribute("fill", "none"), outline.setAttribute("stroke", stroke), outline.setAttribute("stroke-width", String(width)), dash && outline.setAttribute("stroke-dasharray", dash), border.append(outline), node.append(border);
  } else {
    let border = h(doc, "span", "", { "aria-hidden": "true" });
    Object.assign(border.style, {
      position: "absolute",
      inset: "0",
      pointerEvents: "none",
      boxShadow: `inset 0 0 0 ${width}px ${stroke}`
    }), node.append(border);
  }
  return surface;
}
function paintInk(view, node, ink, box) {
  node.dataset.ink = "", node.classList.add("xg-ink"), node.setAttribute("role", "img"), node.setAttribute("aria-label", ink.description || ink.name || view.ctx.t("Ink"));
  let svg = svgNode(view.doc, inkObjectSvg(ink, box.w, box.h));
  svg.setAttribute("aria-hidden", "true"), node.append(svg);
}
function paintPivotChartButtons(view, node, chart) {
  let workbook = view.workbook(), bound = workbook && pivotChartTable(workbook, chart);
  if (!bound) return;
  let { pivot } = bound, visible = pivotChartButtons(chart);
  if (!visible.size) return;
  let layout = pivotFieldLayout(pivot), data = {
    filter: layout.filter ? [layout.filter] : [],
    axis: layout.rows,
    legend: layout.columns,
    value: pivotAreaItems(layout, pivot.calculatedField).values.map((entry) => entry.caption)
  }, host = h(view.doc, "div", "xg-pivot-chart-buttons"), protectedSheet = workbook.sheets[bound.sheet]?.protection, disabled = view.ctx.readOnly() || !bound.canEditFields || !!protectedSheet?.sheet && !protectedSheet.allow?.includes("objects");
  for (let { role, label } of PIVOT_CHART_FIELDS)
    if (visible.has(role))
      for (let field2 of data[role]) {
        let name = view.ctx.t("{role}: {field}", { role: view.ctx.t(label), field: field2 }), button5 = h(view.doc, "button", "", {
          type: "button",
          "aria-haspopup": "dialog",
          "aria-label": name,
          title: disabled ? view.ctx.t("Select an editable PivotChart linked to a worksheet PivotTable.") : name
        });
        button5.textContent = field2, disabled && button5.setAttribute("aria-disabled", "true"), button5.addEventListener("pointerdown", (event) => event.stopPropagation()), button5.addEventListener("keydown", (event) => {
          (event.key === "Enter" || event.key === " ") && event.stopPropagation();
        }), button5.addEventListener("click", (event) => {
          event.stopPropagation(), disabled || view.ctx.dialogs.open("pivot-chart-field", { chart, role, field: field2 });
        }), host.append(button5);
      }
  host.childElementCount && (node.setAttribute("role", "group"), node.append(host));
}

// src/xlsx/grid/drawings.ts
var picture3d, picture3dLoad, bevelled = (type) => type !== void 0 && type !== "none", pictureHas3d = (picture) => !!picture.scene3d || bevelled(picture.shape3d?.bevelTopType) || bevelled(picture.shape3d?.bevelBottomType), DrawingLayer = class {
  #view;
  #nodes = /* @__PURE__ */ new Map();
  #urls = /* @__PURE__ */ new Map();
  /** ActiveX preview pictures by part: a data URL, or empty while it is replayed or unreadable. */
  #previews = /* @__PURE__ */ new Map();
  #generation = 0;
  #cancelDrag;
  #slicerStates = /* @__PURE__ */ new Map();
  /** Index of the form control drop-down whose list is open. */
  #openDrop;
  #closeDrop;
  /** The chart engine's load, while a chart waits for it. */
  #chartWait;
  /** The shape geometry's load, while a shape waits for it. */
  #geometryWait;
  constructor(view) {
    this.#view = view, view.hooks.add(() => this.render());
  }
  /** The selected drawing of the shown sheet, from the selection model. */
  get #selected() {
    let selection = this.#view.ctx.selection.get();
    return selection.sheet === this.#view.sheetIndex() ? selection.drawing : void 0;
  }
  /** Charts depend on cell values: bump after model changes so they redraw. */
  invalidate() {
    this.#cancelDrag?.(), this.#generation++;
  }
  /** Redraws every drawing on the next paint (text measured again) without ending a drag. */
  redraw() {
    this.#generation++;
  }
  #url(partName, contentType) {
    let cached = this.#urls.get(partName);
    if (cached) return cached;
    let bytes = this.#view.workbook()?.source?.parts.get(partName), win = viewOf(this.#view.root);
    if (!bytes || !win?.URL?.createObjectURL) return;
    let url = pictureUrl(bytes, contentType, (blob) => win.URL.createObjectURL(blob));
    return this.#urls.set(partName, url), url;
  }
  /**
   * An ActiveX control's preview picture as a URL once it is ready; the first request replays
   * the picture (a metafile loads its converter) and draws the sheet again when it is done.
   */
  #controlPreview(partName, box) {
    let cached = this.#previews.get(partName);
    if (cached !== void 0) return cached || void 0;
    let bytes = this.#view.workbook()?.source?.parts.get(partName);
    if (!bytes) return;
    this.#previews.set(partName, "");
    let scale = (viewOf(this.#view.root)?.devicePixelRatio ?? 1) * 2;
    controlPreviewDataUrl(partName, bytes, box.w * scale, box.h * scale).catch(() => {
    }).then((url) => {
      url && (this.#previews.set(partName, url), this.redraw(), this.render());
    });
  }
  /** A shape's picture fill: its URL and, for tiling, its pixel size. */
  #fillPicture(partName, contentType) {
    let href = this.#url(partName, contentType);
    if (!href) return;
    let bytes = this.#view.workbook()?.source?.parts.get(partName);
    try {
      let info = bytes && inspectRasterImage(bytes);
      return info ? { href, width: info.pixelWidth, height: info.pixelHeight } : { href };
    } catch {
      return { href };
    }
  }
  render() {
    let view = this.#view, sheet = view.sheet(), keep = /* @__PURE__ */ new Set(), g = view.geometry, actions = view.ctx.runAssignedMacro && !view.ctx.readOnly() && !view.ctx.collaborationActive?.() && !view.ctx.host.hasAttribute("disable-macros") && (view.workbook()?.vba?.trusted || view.ctx.hasVbaEdits?.());
    sheet?.drawings.forEach((drawing, index) => {
      if (drawingHidden(drawing)) return;
      let macro = drawing.kind === "formControl" ? drawing.assignedMacro : actions ? drawingMacro(drawing) : void 0, box = anchorToPixelBox(sheet, drawing.anchor, view.metrics);
      for (let quadrant of QUADRANTS) {
        let pane = g.box(quadrant);
        if (pane.w <= 0 || pane.h <= 0) continue;
        let key = `${view.sheetIndex()}:${index}:${quadrant}`;
        keep.add(key);
        let parent = view.quads[quadrant].drawings, node = this.#nodes.get(key);
        node || (node = h(view.doc, "div", "xg-obj"), node.dataset.index = String(index), node.addEventListener("pointerdown", (event) => this.#press(event, index)), node.addEventListener("change", (event) => {
          let frame = view.sheet()?.drawings[index], list = event.target.closest(
            "[data-timeline-action=level]"
          ), session = view.ctx.session();
          list && frame?.kind === "timeline" && session && !view.ctx.readOnly() && this.#guard(() => session.updateTimeline(frame.name, { level: Number(list.value) }));
        }), node.addEventListener("click", (event) => {
          let frame = view.sheet()?.drawings[index];
          event.detail === 0 && frame?.kind === "slicer" && this.#pressSlicer(event, index, frame, false);
        }), node.addEventListener("dblclick", (event) => {
          let frame = view.sheet()?.drawings[index];
          if (frame?.kind === "unsupported" && frame.shape?.kind === "group" && view.ctx.selection.get().drawing === index && view.ctx.selection.get().groupChild?.length && view.ctx.commands.isEnabled("drawing.edit-equation")) {
            event.stopPropagation(), view.ctx.commands.run("drawing.edit-equation");
            return;
          }
          if (frame?.kind === "unsupported" && frame.shape?.wordArt) {
            event.stopPropagation(), view.ctx.selection.set({ drawing: index }), view.ctx.commands.run("drawing.edit-word-art");
            return;
          }
          if (frame?.kind === "unsupported" && frame.shape?.textBox && !frame.shape.wordArt) {
            event.stopPropagation(), view.ctx.selection.set({ drawing: index }), view.ctx.commands.run(
              frame.shape.equationParagraphs ? "drawing.edit-equation" : "drawing.edit-text-box"
            );
            return;
          }
          if (frame?.kind === "unsupported" && frame.chartExSpace) {
            event.stopPropagation(), view.ctx.selection.set({ drawing: index }), view.ctx.commands.run("chart.format-area");
            return;
          }
          if (frame?.kind === "smartArt") {
            event.stopPropagation(), view.ctx.selection.set({ drawing: index });
            let textPane = view.ctx.commands.get("smartart.textPane");
            textPane && !textPane.checked?.(view.ctx) && view.ctx.commands.run("smartart.textPane");
            return;
          }
          let series = event.currentTarget.xgSeriesHit, part = event.currentTarget.xgChartPart;
          series === void 0 && part === void 0 || (event.stopPropagation(), view.ctx.selection.set({ drawing: index }), series !== void 0 ? view.ctx.commands.run("chart.format-series", series) : view.ctx.commands.run("chart.format-area", part));
        }), this.#nodes.set(key, node)), node.parentNode !== parent && parent.append(node), place(node, box.x, box.y, box.w, box.h);
        let open = drawing.kind === "formControl" && this.#openDrop === index;
        node.style.zIndex = String(open ? sheet.drawings.length : index), node.style.transform = drawing.kind === "image" && (drawing.rotation || drawing.flipH || drawing.flipV) ? `rotate(${drawing.rotation ?? 0}deg) scale(${drawing.flipH ? -1 : 1}, ${drawing.flipV ? -1 : 1})` : "";
        let multi = drawing.kind === "slicer" && this.#slicerState(drawing.name).multi, groupActions = !!actions && drawing.kind === "unsupported" && drawing.shape?.kind === "group", sig = `${drawing.kind}:${Math.round(box.w)}x${Math.round(box.h)}:${this.#generation}:${multi}:${open}:${macro ?? ""}:${groupActions}`;
        node.xgSig !== sig && (node.xgSig = sig, this.#paint(node, drawing, box, groupActions), macro && drawing.kind !== "formControl" && paintDrawingMacro(view, node, drawing, macro), node.xgActions = groupActions || macro ? node.querySelectorAll(".xg-drawing-action") : void 0), this.#selection(node, index);
      }
    });
    for (let [key, node] of this.#nodes)
      keep.has(key) || (node.remove(), this.#nodes.delete(key));
  }
  #paint(node, drawing, box, groupActions) {
    (drawingNeedsGeometry(drawing) || drawing.kind === "image" && pictureNeedsStyleSvg(drawing)) && this.#awaitGeometry();
    let view = this.#view, doc = view.doc;
    node.replaceChildren(), node.className = "xg-obj", delete node.dataset.ink, node.style.boxShadow = "", node.style.filter = "", node.style.overflow = "", node.removeAttribute("aria-describedby"), node.removeAttribute("role"), node.removeAttribute("aria-label");
    let alt = drawing.kind === "image" && (drawing.description || drawing.name) || view.ctx.t("Picture"), surface = drawing.kind === "image" ? paintPictureFrame(node, drawing, box, view.zoom() / 100, view.workbook()?.theme) : node;
    if (drawing.kind === "image" && (surface.hasAttribute("data-picture-art") || needsPicturePixels(drawing.effects ?? []) || drawing.layout?.tile || Object.values(drawing.layout?.fillRect ?? {}).some((value) => value !== 0))) {
      let url = drawing.svgPartName && this.#url(drawing.svgPartName, "image/svg+xml") || this.#url(drawing.partName, drawing.contentType);
      url && surface.append(pictureArt(doc, drawing, url, box)), node.setAttribute("role", "img"), node.setAttribute("aria-label", alt);
    } else if (drawing.kind === "image") {
      let img = h(doc, "img", "", {
        alt,
        draggable: "false"
      }), url = this.#url(drawing.partName, drawing.contentType);
      url && (img.src = url);
      let rect = imageRectFromCrop(
        { x: 0, y: 0, width: box.w, height: box.h },
        { cropLeft: 0, cropTop: 0, cropRight: 0, cropBottom: 0, ...drawing.crop }
      );
      if (Object.assign(img.style, {
        position: "absolute",
        left: `${rect.x}px`,
        top: `${rect.y}px`,
        width: `${rect.width}px`,
        height: `${rect.height}px`,
        maxWidth: "none"
      }), drawing.effects?.length) {
        let svg = doc.createElementNS("http://www.w3.org/2000/svg", "svg");
        svg.setAttribute("width", "0"), svg.setAttribute("height", "0"), svg.setAttribute("aria-hidden", "true");
        let defs = doc.createElementNS(svg.namespaceURI, "defs");
        svg.append(defs);
        let effects2 = pictureEffectFilter(doc, defs, drawing.effects);
        effects2.filter && (img.style.filter = effects2.filter), node.dataset.unappliedPictureEffects = effects2.unapplied.join(", "), surface.append(svg);
      }
      surface.append(img);
    } else if (drawing.kind === "model3d" || drawing.kind === "embeddedObject") {
      let img = h(doc, "img", "", {
        alt: drawing.name || view.ctx.t(drawing.kind === "model3d" ? "3D Models" : "Embedded Object"),
        draggable: "false"
      }), url = this.#url(drawing.previewPartName, drawing.previewContentType);
      url && (img.src = url), img.style.objectFit = "contain", node.append(img);
    } else if (drawing.kind === "chart")
      this.#paintChart(node, drawing, box);
    else if (drawing.kind === "slicer")
      paintSlicer(node, drawing, box.w, box.h, {
        ctx: view.ctx,
        workbook: view.workbook(),
        state: this.#slicerState(drawing.name)
      });
    else if (drawing.kind === "timeline")
      paintTimeline(node, drawing, box.w, box.h, view.ctx, view.workbook());
    else if (drawing.kind === "smartArt")
      this.#paintSmartArt(node, drawing, box);
    else if (drawing.kind === "formControl")
      paintFormControl(
        view,
        node,
        drawing,
        box,
        this.#openDrop === Number(node.dataset.index),
        (part) => this.#controlPreview(part, box)
      );
    else if (drawing.kind === "ink")
      paintInk(view, node, drawing, box);
    else if (drawing.kind === "unsupported" && drawing.shape) {
      let pictures = [];
      paintShape(
        view,
        node,
        drawing.shape,
        box,
        `xs${view.sheetIndex()}_${node.dataset.index}_`,
        (member, at) => this.#memberSvg(member, at, pictures),
        (partName, contentType) => this.#fillPicture(partName, contentType),
        groupActions ? drawing : void 0
      ), pictures.length && node.querySelectorAll("[data-picture-art]").forEach((slot, i) => {
        let picture = pictures[i];
        picture && slot.append(picture);
      });
    } else drawing.chartEx ? this.#paintChart(node, drawing.chartEx, box) : (node.classList.add("xg-obj-unsupported"), node.textContent = view.ctx.t("{name} (not shown)", { name: drawing.description }));
    drawing.kind === "image" && pictureHas3d(drawing) && this.#paint3d(node, drawing, box);
  }
  /**
   * A workbook with a shape has loaded the shape geometry before it is shown, so this only waits
   * for a shape that arrived another way (a collaborator's insert): it is drawn as its box until
   * the geometry has loaded and the sheet repaints. The wait is a pending load, not a listener, so
   * nothing global holds the layer once the load has settled.
   */
  #awaitGeometry() {
    currentXlsxGeometryKit() && currentXlsxShapePaintKit() || this.#geometryWait || (this.#geometryWait = Promise.all([loadXlsxGeometryEngine(), loadXlsxShapePaintEngine()]).then(
      () => {
        this.redraw(), this.render();
      },
      () => this.#geometryWait = void 0
    ));
  }
  /** SmartArt, from the SmartArt UI loaded the first time a sheet shows a diagram. */
  #paintSmartArt(node, drawing, box) {
    let view = this.#view, kit2 = loadedSmartArtKit();
    if (kit2) {
      kit2.paintSmartArt(
        view.ctx,
        node,
        drawing,
        view.workbook()?.theme,
        box,
        (part) => this.#url(part, imageContentType(part))
      );
      return;
    }
    node.classList.add("xg-smartart"), node.setAttribute("role", "img"), node.setAttribute("aria-label", drawing.name || view.ctx.t("SmartArt graphic")), loadSmartArtKit().then(
      () => {
        this.redraw(), this.render();
      },
      () => {
      }
    );
  }
  /** Picture Style 3-D, from a module loaded the first time a sheet shows such a picture. */
  #paint3d(node, picture, box) {
    if (picture3d) {
      picture3d.paintPicture3d(node, picture, box, this.#view.zoom() / 100);
      return;
    }
    picture3dLoad ??= import('./picture-3d-OHAW67E6.js'), picture3dLoad.then((module) => {
      picture3d = module, this.redraw(), this.render();
    });
  }
  /** A picture or chart inside a group, drawn into the group's SVG at its box. */
  #memberSvg(node, at, pictures) {
    let member = node.member, w = Math.max(1, at.w), h2 = Math.max(1, at.h);
    if (member?.kind === "image") {
      let url = member.svgPartName && this.#url(member.svgPartName, "image/svg+xml") || this.#url(member.partName, member.contentType);
      if (!url) return "";
      let style2 = pictureStyleMarkup(
        member,
        { w, h: h2 },
        this.#view.zoom() / 100,
        this.#view.workbook()?.theme
      );
      if (style2)
        return pictures.push(pictureArt(this.#view.doc, member, url, { w, h: h2 })), `<g transform="translate(${at.x} ${at.y})">${style2}</g>`;
      let rect = imageRectFromCrop(
        { x: 0, y: 0, width: w, height: h2 },
        { cropLeft: 0, cropTop: 0, cropRight: 0, cropBottom: 0, ...member.crop }
      ), escaped = url.replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;");
      return `<svg x="${at.x}" y="${at.y}" width="${w}" height="${h2}" viewBox="0 0 ${w} ${h2}" style="overflow:hidden"><image href="${escaped}" x="${rect.x}" y="${rect.y}" width="${rect.width}" height="${rect.height}" preserveAspectRatio="none"/></svg>`;
    }
    let workbook = this.#view.workbook();
    if (member?.kind !== "chart" || !workbook) return "";
    let kit2 = this.#chartKit();
    if (!kit2) return "";
    let { chartView, renderChartSvg } = kit2;
    try {
      let evaluate = createRefEvaluator(workbook, this.#view.ctx.session()?.calc, {
        sheet: this.#view.sheetIndex()
      }), model = chartView(workbook, this.#view.sheetIndex(), member, evaluate), view = this.#view, markup = renderChartSvg(model, Math.max(10, w), Math.max(10, h2), {
        measureText: (content, font) => view.measurer.measure(content, font),
        measureFont: (font) => view.measurer.fontMetrics(font)
      });
      return `<g transform="translate(${at.x} ${at.y})">${markup}</g>`;
    } catch {
      return "";
    }
  }
  /**
   * The chart painter, or undefined while it loads: a workbook with a chart has loaded it before it
   * is shown, so this only waits for a chart that arrived another way (a collaborator's insert).
   * The chart shows its labelled frame until the painter is ready and the sheet repaints.
   */
  #chartKit() {
    let kit2 = loadedChartPainter();
    return !kit2 && !this.#chartWait && (this.#chartWait = loadChartPainter().then(
      () => {
        this.redraw(), this.render();
      },
      () => this.#chartWait = void 0
    )), kit2;
  }
  #paintChart(node, drawing, box) {
    let view = this.#view, doc = view.doc;
    node.classList.add("xg-chart");
    let workbook = view.workbook(), kit2 = workbook && this.#chartKit(), readout = "";
    if (workbook && kit2) {
      let { chartDataDescription, chartView, renderChartSvg } = kit2;
      try {
        let evaluate = createRefEvaluator(workbook, view.ctx.session()?.calc, {
          sheet: view.sheetIndex()
        }), model = chartView(workbook, view.sheetIndex(), drawing, evaluate);
        readout = chartDataDescription(model);
        let w = Math.max(10, box.w), height = Math.max(10, box.h), chartSvg = renderChartSvg(model, w, height, {
          ...drawing.description ? { altText: drawing.description } : {},
          measureText: (content, font) => view.measurer.measure(content, font),
          measureFont: (font) => view.measurer.fontMetrics(font)
        }), overlay = withChartUserShapes(chartSvg, drawing.userShapes, w, height, {
          theme: workbook.theme,
          scale: view.zoom() / 100,
          idPrefix: `xcu${view.sheetIndex()}_${node.dataset.index}_`
        }), chartNode = parseSvgPreview(doc, overlay);
        if (!chartNode) throw new Error("Cannot parse the rendered chart SVG");
        node.append(chartNode);
      } catch {
        node.textContent = view.ctx.t("This chart could not be displayed.");
      }
    }
    node.setAttribute("role", "img");
    let name = kit2 ? kit2.chartAccessibleName(drawing, drawing.description) : drawing.description?.trim() || drawing.title?.trim();
    if (node.setAttribute("aria-label", name || view.ctx.t("Chart")), readout) {
      let id = `xs${view.sheetIndex()}_${node.dataset.index}_desc`, description = h(doc, "span", "xg-obj-desc", { id, hidden: "" });
      description.textContent = readout, node.append(description), node.setAttribute("aria-describedby", id);
    }
    drawing.chartSpace?.pivotSource && paintPivotChartButtons(view, node, drawing);
  }
  #selection(node, index) {
    let indices = selectedDrawings(this.#view.ctx), selected2 = indices.includes(index);
    node.classList.toggle("xg-obj-sel", selected2);
    for (let action of node.xgActions ?? [])
      action.disabled !== selected2 && (action.disabled = selected2);
    if (!selected2 || indices.length > 1)
      for (let grip of node.querySelectorAll(".xg-grip")) grip.remove();
    else if (!node.querySelector(".xg-grip"))
      for (let pos of ["nw", "ne", "sw", "se"]) {
        let grip = h(this.#view.doc, "div", "xg-grip", { "data-grip": pos });
        grip.style.left = pos.includes("w") ? "-4px" : "calc(100% - 4px)", grip.style.top = pos.includes("n") ? "-4px" : "calc(100% - 4px)", grip.style.cursor = pos === "nw" || pos === "se" ? "nwse-resize" : "nesw-resize", node.append(grip);
      }
  }
  deselect() {
    this.#selected !== void 0 && this.#view.ctx.selection.set({ drawing: void 0 });
  }
  #press(event, index) {
    let view = this.#view;
    if (event.stopPropagation(), event.button !== 0) return;
    this.#cancelDrag?.(), event.target.closest?.("select") || event.preventDefault();
    let sheet = view.sheet(), drawing = sheet?.drawings[index];
    if (!sheet || !drawing) return;
    let node = event.currentTarget;
    if (drawing.kind === "slicer" && this.#pressSlicer(event, index, drawing) || drawing.kind === "timeline" && this.#pressTimeline(event, index, drawing, node)) return;
    if (event.ctrlKey || event.metaKey || event.shiftKey) {
      selectDrawing(view.ctx, index, true), view.ctx.grid()?.focus();
      return;
    }
    if (event.target.closest(".xg-drawing-action") || drawing.kind === "formControl" && this.#selected !== index && pressFormControl(view, event, drawing, node, {
      isOpen: () => this.#openDrop === index,
      toggleOpen: (open) => this.#setOpen(open ? index : void 0),
      refresh: () => {
        this.invalidate(), this.render();
      }
    }))
      return;
    let series = event.target.closest("[data-chart-series]")?.dataset.chartSeries;
    node.xgSeriesHit = series === void 0 ? void 0 : Number(series);
    let part = event.target.closest("[data-chart-part]")?.dataset.chartPart;
    node.xgChartPart = CHART_FILL_PARTS.includes(part) ? part : void 0;
    let equationPath = drawing.kind === "unsupported" && drawing.shape?.kind === "group" ? event.target.closest("[data-equation-path]")?.dataset.equationPath : void 0;
    view.ctx.selection.set({
      drawing: index,
      ...equationPath && { groupChild: equationPath.split(".").map(Number) }
    }), view.ctx.grid()?.focus();
    let session = view.ctx.session();
    if (view.ctx.readOnly() || !session) return;
    let grip = event.target.closest("[data-grip]")?.dataset.grip, start = view.clientToView(event.clientX, event.clientY), origin = anchorToPixelBox(sheet, drawing.anchor, view.metrics), box = origin, move = (e) => {
      let p = view.clientToView(e.clientX, e.clientY), dx = p.x - start.x, dy = p.y - start.y, startBox = { x: origin.x, y: origin.y, width: origin.w, height: origin.h }, next = grip ? applyResize(startBox, grip, dx, dy, 1, { minSize: 8 }) : applyDragDelta(startBox, dx, dy, 1);
      box = { x: Math.max(0, next.x), y: Math.max(0, next.y), w: next.width, h: next.height }, place(node, box.x, box.y, box.w, box.h);
    }, up = () => {
      this.#cancelDrag = void 0, (box.x !== origin.x || box.y !== origin.y || box.w !== origin.w || box.h !== origin.h) && session.setDrawingAnchor(
        view.sheetIndex(),
        index,
        pixelBoxToAnchor(sheet, box, view.metrics, drawing.anchor)
      );
    };
    this.#cancelDrag = trackPointerGesture(node, event.pointerId, {
      move,
      commit: up,
      cancel: () => {
        this.#cancelDrag = void 0, place(node, origin.x, origin.y, origin.w, origin.h);
      }
    });
  }
  /** Closes an open form control drop-down list. */
  closeDropDown() {
    this.#setOpen(void 0);
  }
  /** Opens or closes a form control drop-down list; a press anywhere else closes it. */
  #setOpen(index) {
    if (this.#openDrop !== index) {
      if (this.#closeDrop?.(), this.#closeDrop = void 0, this.#openDrop = index, index !== void 0) {
        let doc = this.#view.doc, close = (event) => {
          event.target?.closest?.(".xg-formcontrol") || this.#setOpen(void 0);
        };
        doc.addEventListener("pointerdown", close, true), this.#closeDrop = () => doc.removeEventListener("pointerdown", close, true);
      }
      this.render();
    }
  }
  /** Runs an edit from a timeline or slicer control and reports a refusal as a toast. */
  #guard(run) {
    try {
      run();
    } catch (error) {
      this.#view.ctx.toast(
        this.#view.ctx.t(error instanceof Error ? error.message : String(error)),
        "warning"
      );
    }
  }
  /** Handles a press on a timeline control; false lets the press move or resize the frame. */
  #pressTimeline(event, index, frame, node) {
    let target52 = event.target, view = this.#view, list = target52.closest("[data-timeline-action=level]"), clear = target52.closest("[data-timeline-action=clear]"), cell = target52.closest("[data-period]");
    if (!list && !clear && !cell) return false;
    if (view.ctx.selection.set({ drawing: index }), list) return true;
    view.ctx.grid()?.focus();
    let found = timelineOf(view.workbook(), frame, view.ctx.locale()), session = view.ctx.session();
    if (!found || !session || view.ctx.readOnly()) return true;
    if (clear)
      return this.#guard(() => session.setTimelineSelection(found.cache.name, null)), true;
    let track = cell.closest(".xg-tl-track");
    if (!track) return true;
    let last = found.view.periods.length - 1, start = Number(cell.dataset.period), anchor = event.shiftKey && found.view.selected ? found.view.selected[0] : start, current = start, cells = [...track.querySelectorAll("[data-period]")], preview = () => {
      let [from, to] = [Math.min(anchor, current), Math.max(anchor, current)];
      for (let el4 of cells) {
        let i = Number(el4.dataset.period);
        el4.classList.toggle("xg-tl-on", i >= from && i <= to);
      }
    };
    return preview(), node.setPointerCapture?.(event.pointerId), trackPointerGesture(node, event.pointerId, {
      move: (move) => {
        current = Math.max(0, Math.min(last, periodAt(track, move.clientX))), preview();
      },
      commit: () => {
        let only = found.view.selected, selection = only && only[0] === start && only[1] === start && anchor === current ? null : selectionOfPeriods(found.view.periods, anchor, current);
        this.#guard(() => session.setTimelineSelection(found.cache.name, selection ?? null)), this.invalidate(), this.render();
      },
      cancel: () => {
        this.invalidate(), this.render();
      }
    }), true;
  }
  #slicerState(name) {
    let state = this.#slicerStates.get(name);
    return state || this.#slicerStates.set(name, state = { multi: false }), state;
  }
  /** Handles a press on a slicer button; false lets the press move or resize the slicer. */
  #pressSlicer(event, index, frame, pointer = true) {
    let target52 = event.target, view = this.#view, item = target52.closest("[data-slicer-item]"), tool2 = target52.closest("[data-slicer-action]");
    if (!item && !tool2) return false;
    view.ctx.selection.set({ drawing: index }), pointer && view.ctx.grid()?.focus();
    let found = slicerOf(view.workbook(), frame), session = view.ctx.session(), state = this.#slicerState(frame.name);
    if (!found || !session || view.ctx.readOnly()) return true;
    try {
      if (tool2?.dataset.slicerAction === "multi")
        state.multi = !state.multi, this.invalidate(), this.render();
      else if (tool2?.dataset.slicerAction === "clear")
        delete state.anchor, session.setSlicerSelection(found.cache.name, null);
      else if (item?.dataset.slicerItem !== void 0) {
        let key = item.dataset.slicerItem, keys = slicerClickResult(found.items, key, event, state);
        state.anchor = key, session.setSlicerSelection(found.cache.name, keys);
      }
    } catch (error) {
      view.ctx.toast(view.ctx.t(error instanceof Error ? error.message : String(error)), "warning");
    }
    return true;
  }
  /** Moves the selected drawing by a few pixels (arrow keys); false when nothing is selected. */
  nudge(dx, dy) {
    let view = this.#view, index = this.#selected, sheet = view.sheet(), drawing = index === void 0 ? void 0 : sheet?.drawings[index], session = view.ctx.session();
    if (index === void 0 || !sheet || !drawing) return false;
    if (!session || view.ctx.readOnly()) return true;
    let box = anchorToPixelBox(sheet, drawing.anchor, view.metrics), next = { ...box, x: Math.max(0, box.x + dx), y: Math.max(0, box.y + dy) };
    return session.setDrawingAnchor(
      view.sheetIndex(),
      index,
      pixelBoxToAnchor(sheet, next, view.metrics, drawing.anchor)
    ), true;
  }
  destroy() {
    this.#cancelDrag?.(), this.#closeDrop?.();
    let win = viewOf(this.#view.root);
    for (let url of this.#urls.values()) win?.URL?.revokeObjectURL?.(url);
    this.#urls.clear();
    for (let node of this.#nodes.values()) node.remove();
    this.#nodes.clear();
  }
};
function accessibleCellText(view, row2, col) {
  let cell = view.cellViewAt(row2, col);
  return cell?.picture ? cell.picture.altText || view.ctx.t("Picture") : cell?.text ?? "";
}
function describeSelection(view, selection) {
  let t = view.ctx.t, { row: row2, col } = selection.active, sheet = view.sheet(), about = sheet ? describeCell(sheet, selection.active) : void 0, r1c1 = view.ctx.workbook()?.refMode === "R1C1", ref = r1c1 ? formatR1C1Address(selection.active) : about?.ref ?? formatAddress(selection.active), text3 = accessibleCellText(view, row2, col), cell = text3 ? t("{ref}, {value}", { ref, value: text3 }) : t("{ref}, blank", { ref });
  about?.header && (cell = t("{header}, {cell}", { header: about.header, cell }));
  let parts = [cell];
  return about?.formula && parts.push(
    t("Formula: {formula}", {
      formula: r1c1 ? formulaToR1C1(about.formula, selection.active) : about.formula
    })
  ), about?.comment && parts.push(t("Comment: {text}", { text: about.comment })), selectionCellCount(selection) > 1 && parts.push(t("Selected {range}", { range: selectionRef(selection) })), parts.join(". ");
}
var inRanges = (ranges, row2, col) => ranges.some(
  (r) => row2 >= r.start.row && row2 <= r.end.row && col >= r.start.col && col <= r.end.col
), instances = 0, SETTLE_MS = 120, GridA11y = class {
  live;
  /** The accessible grid: a header row of column headers, then one row per sheet row. */
  grid;
  input;
  #view;
  #editing;
  #timer;
  #prefix = `xg-a11y-${++instances}-`;
  #header;
  #headerCols = "";
  #rows = /* @__PURE__ */ new Map();
  #active;
  #synced;
  #settle;
  /**
   * A paint for a new selection syncs at once, so the active cell is pointed at in the same
   * frame. Other paints (scrolling, model changes) sync once they stop for SETTLE_MS: rebuilding
   * the layer on every scroll frame measurably slowed scrolling.
   */
  #hook = () => {
    this.#settle && clearTimeout(this.#settle), this.#settle = void 0, this.grid.isConnected && (this.#view.ctx.selection.get() !== this.#synced ? this.sync() : this.#settle = setTimeout(() => this.sync(), SETTLE_MS));
  };
  constructor(view, input, editing16) {
    this.#view = view, this.#editing = editing16, this.input = input;
    let doc = view.doc;
    this.grid = h(doc, "div", "xg-a11y", {
      role: "grid",
      "aria-label": view.ctx.t("Spreadsheet grid"),
      "aria-rowcount": String(MAX_ROW + 1),
      "aria-colcount": String(MAX_COL + 1),
      "aria-multiselectable": "true"
    }), this.#header = h(doc, "div", "", { role: "row" }), this.grid.append(this.#header), this.live = h(doc, "div", "xg-live", { "aria-live": "polite", role: "status" }), view.root.append(this.grid, this.live), view.hooks.add(this.#hook);
  }
  /** Labels the sink and announces (debounced) the new active cell after a selection change. */
  update(selection) {
    let text3 = describeSelection(this.#view, selection);
    this.#editing() || this.input.setAttribute("aria-label", text3), this.#timer && clearTimeout(this.#timer), this.#timer = setTimeout(() => {
      this.live.textContent = text3;
    }, 150);
  }
  /** Rebuilds the rows that changed after a paint, then points the sink at the active cell. */
  sync() {
    let view = this.#view, selection = view.ctx.selection.get();
    this.#synced = selection, this.#settle && clearTimeout(this.#settle), this.#settle = void 0;
    let shown3 = selection.sheet === view.sheetIndex(), active2 = shown3 ? view.activeRange().start : void 0, area = accessibleWindow(view.sheet(), view.visible, active2), numericColumns = view.ctx.workbook()?.refMode === "R1C1", colsKey = `${numericColumns}:${area.cols.join(",")}`;
    colsKey !== this.#headerCols && (this.#headerCols = colsKey, this.#header.replaceChildren(
      ...area.cols.map((col) => {
        let node = h(view.doc, "div", "", {
          role: "columnheader",
          "aria-colindex": String(col + 1)
        });
        return node.textContent = numericColumns ? String(col + 1) : columnLabel(col), node;
      })
    ));
    let keep = new Set(area.rows);
    for (let [row2, node] of this.#rows)
      keep.has(row2) || (node.remove(), this.#rows.delete(row2));
    let ranges = shown3 ? selection.ranges : [], previous = this.#header;
    for (let row2 of area.rows) {
      let node = this.#rows.get(row2);
      node || (node = h(view.doc, "div", "", { role: "row", "aria-rowindex": String(row2 + 1) }), this.#rows.set(row2, node));
      let cells = [];
      for (let col of area.cols)
        area.covered.has(cellKey(row2, col)) || cells.push({
          col,
          selected: inRanges(ranges, row2, col),
          text: accessibleCellText(view, row2, col)
        });
      let sig = cells.map((c) => `${c.col}${c.selected ? "+" : "-"}${c.text}`).join("\0");
      node.xgSig !== sig && (node.xgSig = sig, this.#fillRow(node, row2, area, cells)), previous.nextSibling !== node && previous.after(node), previous = node;
    }
    this.#point(active2);
  }
  #fillRow(node, row2, area, cells) {
    let doc = this.#view.doc, head = h(doc, "div", "", { role: "rowheader" });
    head.textContent = String(row2 + 1), node.xgCells = /* @__PURE__ */ new Map();
    for (let { col, selected: selected2, text: text3 } of cells) {
      let cell = h(doc, "div", "", {
        role: "gridcell",
        id: `${this.#prefix}${row2}-${col}`,
        "aria-colindex": String(col + 1),
        "aria-selected": String(selected2)
      }), span = area.spans.get(cellKey(row2, col));
      span && span.rows > 1 && cell.setAttribute("aria-rowspan", String(span.rows)), span && span.cols > 1 && cell.setAttribute("aria-colspan", String(span.cols)), cell.textContent = text3, node.xgCells.set(col, cell);
    }
    node.replaceChildren(head, ...node.xgCells.values());
  }
  /**
   * Points the focus sink at the active cell's grid cell (while not editing, so typed text is
   * still read from the editor), places that cell over the painted one for magnifiers and
   * focus highlights, and refreshes the label, which may change without a selection change
   * (the file opened, an undo, a recalculation).
   */
  #point(active2) {
    let view = this.#view, editing16 = this.#editing(), cell = active2 ? this.#rows.get(active2.row)?.xgCells?.get(active2.col) : void 0;
    if (this.#active !== cell && (this.#active?.removeAttribute("style"), this.#active = cell), cell && !editing16 && view.ctx.selection.get().drawing === void 0) {
      this.input.getAttribute("aria-activedescendant") !== cell.id && this.input.setAttribute("aria-activedescendant", cell.id);
      let box = view.geometry.rangeBox(view.activeRange()), g = view.geometry;
      box.x >= 0 && box.y >= 0 && box.x + box.w <= g.width && box.y + box.h <= g.height ? cell.style.cssText = `left:${box.x}px;top:${box.y}px;width:${box.w}px;height:${box.h}px` : cell.removeAttribute("style");
    } else this.input.removeAttribute("aria-activedescendant");
    if (!editing16) {
      let label = describeSelection(view, view.ctx.selection.get());
      this.input.getAttribute("aria-label") !== label && this.input.setAttribute("aria-label", label);
    }
  }
  destroy() {
    this.#timer && clearTimeout(this.#timer), this.#settle && clearTimeout(this.#settle), this.#view.hooks.delete(this.#hook), this.grid.remove(), this.live.remove();
  }
};
function currentRegionOrAll(sheet, selection) {
  let region = normalizeRange(currentRegion(sheet, selection.active)), single2 = region.start.row === region.end.row && region.start.col === region.end.col, last = selection.ranges[selection.ranges.length - 1], same = last && last.start.row === region.start.row && last.start.col === region.start.col && last.end.row === region.end.row && last.end.col === region.end.col;
  return single2 || same ? void 0 : region;
}
function fillPlan(range2, axis) {
  let r = normalizeRange(range2);
  if (axis === "down") {
    if (r.start.row === r.end.row) {
      if (r.start.row === 0) return;
      let source = {
        start: { row: r.start.row - 1, col: r.start.col },
        end: { row: r.start.row - 1, col: r.end.col }
      };
      return { source, target: { start: source.start, end: r.end } };
    }
    return { source: { start: r.start, end: { row: r.start.row, col: r.end.col } }, target: r };
  }
  if (r.start.col === r.end.col) {
    if (r.start.col === 0) return;
    let source = {
      start: { row: r.start.row, col: r.start.col - 1 },
      end: { row: r.end.row, col: r.start.col - 1 }
    };
    return { source, target: { start: source.start, end: r.end } };
  }
  return { source: { start: r.start, end: { row: r.end.row, col: r.start.col } }, target: r };
}
var hasSession = (ctx) => ctx.session() !== void 0;
function gridCommands(host) {
  let fill = (ctx, axis) => {
    let session = ctx.session();
    if (!session) return;
    let sheet = ctx.activeSheet();
    session.batch(axis === "down" ? "Fill Down" : "Fill Right", () => {
      for (let range2 of ctx.selection.get().ranges) {
        let plan = fillPlan(range2, axis);
        plan && session.fill(sheet, plan.source, plan.target, "copy");
      }
    });
  };
  return [
    {
      id: "edit.copy",
      label: "Copy",
      icon: "copy",
      shortcut: "Ctrl+C",
      enabled: hasSession,
      run: () => {
        host.clipboard.writeSystem(false);
      }
    },
    {
      id: "edit.cut",
      label: "Cut",
      icon: "cut",
      shortcut: "Ctrl+X",
      editing: true,
      enabled: hasSession,
      run: () => {
        host.clipboard.writeSystem(true);
      }
    },
    {
      id: "edit.paste",
      label: "Paste",
      icon: "paste",
      shortcut: "Ctrl+V",
      editing: true,
      enabled: hasSession,
      run: async (_ctx, arg) => {
        await host.clipboard.pasteSystem(resolvePasteOptions(arg));
      }
    },
    {
      id: "edit.paste-values",
      label: "Paste Values",
      icon: "paste",
      editing: true,
      enabled: hasSession,
      run: () => host.clipboard.pasteSystem("values").then(() => {
      })
    },
    {
      id: "edit.paste-special",
      label: "Paste Special...",
      icon: "paste",
      shortcut: "Ctrl+Alt+V",
      editing: true,
      enabled: hasSession,
      run: async (ctx) => {
        let result = await ctx.dialogs.open("paste-special");
        result !== void 0 && await host.clipboard.pasteSystem(resolvePasteOptions(result)), ctx.grid()?.focus();
      }
    },
    {
      id: "edit.undo",
      label: "Undo",
      icon: "undo",
      shortcut: "Ctrl+Z",
      editing: true,
      enabled: (ctx) => !!historyOf(ctx)?.canUndo() || host.isEditing(),
      run: (ctx) => {
        if (host.isEditing()) return host.cancelEdit();
        historyOf(ctx)?.undo();
      }
    },
    {
      id: "edit.redo",
      label: "Redo",
      icon: "redo",
      shortcut: "Ctrl+Y",
      editing: true,
      enabled: (ctx) => !!historyOf(ctx)?.canRedo(),
      run: (ctx) => {
        historyOf(ctx)?.redo();
      }
    },
    {
      id: "edit.select-all",
      label: "Select All",
      shortcut: "Ctrl+A",
      enabled: hasSession,
      run: () => host.selectAll()
    },
    {
      id: "edit.delete",
      label: "Clear Contents",
      icon: "eraser",
      shortcut: "Delete",
      editing: true,
      enabled: hasSession,
      run: (ctx) => {
        let session = ctx.session();
        if (!session) return;
        let sheet = ctx.activeSheet(), ranges = ctx.selection.get().ranges;
        session.batch("Clear Contents", () => {
          for (let range2 of ranges) session.clearRange(sheet, range2, "contents");
        });
      }
    },
    {
      id: "edit.fill-down",
      label: "Fill Down",
      shortcut: "Ctrl+D",
      editing: true,
      enabled: hasSession,
      run: (ctx) => fill(ctx, "down")
    },
    {
      id: "edit.fill-right",
      label: "Fill Right",
      shortcut: "Ctrl+R",
      editing: true,
      enabled: hasSession,
      run: (ctx) => fill(ctx, "right")
    },
    {
      id: "grid.pick-from-list",
      label: "Pick From Drop-down List...",
      shortcut: "Alt+Down",
      editing: true,
      enabled: hasSession,
      run: () => {
        host.openValidationList();
      }
    }
  ];
}
var ARROWS = {
  ArrowUp: ["up", "ctrlUp"],
  ArrowDown: ["down", "ctrlDown"],
  ArrowLeft: ["left", "ctrlLeft"],
  ArrowRight: ["right", "ctrlRight"]
};
function navigationKey(event) {
  let ctrl = event.ctrlKey || event.metaKey, arrow = ARROWS[event.key];
  if (arrow) return ctrl ? arrow[1] : arrow[0];
  if (event.key === "Home") return ctrl ? "ctrlHome" : "home";
  if (event.key === "End") return ctrl ? "ctrlEnd" : void 0;
  if (!ctrl) {
    if (event.key === "PageUp") return "pageUp";
    if (event.key === "PageDown") return "pageDown";
  }
}
var consume = (event) => {
  event.preventDefault(), event.stopPropagation();
};
function readyKeyDown(host, event) {
  let { view, selection, editor } = host, ctx = view.ctx, ctrl = event.ctrlKey || event.metaKey;
  if (event.isComposing) return;
  let nav = navigationKey(event);
  if (nav && !event.altKey) {
    consume(event), selection.move(nav, event.shiftKey);
    return;
  }
  if (event.key === "Alt" || event.key === "Control" || event.key === "Shift" || event.key === "Meta")
    return;
  if (event.altKey && event.key === "ArrowDown") {
    host.openValidationList() && consume(event);
    return;
  }
  switch (event.key) {
    case "Enter":
      if (ctrl || event.altKey) return;
      consume(event), selection.advance(event.shiftKey ? "up" : "down");
      return;
    case "Tab":
      if (ctrl || event.altKey) return;
      consume(event), selection.advance(event.shiftKey ? "left" : "right");
      return;
    case "F2":
      if (event.shiftKey || ctrl || event.altKey) return;
      consume(event), editor.begin({ mode: "edit" });
      return;
    case "Delete":
      if (ctrl || event.altKey) return;
      consume(event), ctx.commands.run("edit.delete");
      return;
    case "Backspace":
      if (ctrl || event.altKey || ctx.readOnly()) return;
      consume(event), editor.begin({ mode: "enter", text: "" });
      return;
    case "Escape":
      host.clearMarquee() && consume(event);
      return;
    case "ContextMenu":
      consume(event), host.openCellMenu();
      return;
    case "F10":
      event.shiftKey && (consume(event), host.openCellMenu());
      return;
  }
  let key = event.key.toLowerCase();
  if (ctrl && !event.altKey) {
    if (key === "a" && !event.shiftKey) {
      consume(event);
      let sheet = view.sheet(), range2 = sheet ? currentRegionOrAll(sheet, selection.get()) : void 0;
      range2 ? selection.set({
        ...selection.get(),
        anchor: { ...selection.get().active },
        ranges: [range2]
      }) : selection.all();
      return;
    }
    if (key === " " || event.code === "Space") {
      consume(event);
      let r = selection.get().ranges[selection.get().ranges.length - 1];
      selection.cols(r?.start.col ?? 0, r?.end.col ?? 0);
      return;
    }
    if (key === "d" || key === "r") {
      consume(event), ctx.commands.run(key === "d" ? "edit.fill-down" : "edit.fill-right");
      return;
    }
    if (key === "c" || key === "x") {
      event.stopPropagation(), host.prepareCopy(key === "x");
      return;
    }
    if (key === "v") {
      event.stopPropagation();
      return;
    }
    return;
  }
  if (event.shiftKey && (key === " " || event.code === "Space") && !ctrl) {
    consume(event);
    let r = selection.get().ranges[selection.get().ranges.length - 1];
    selection.rows(r?.start.row ?? 0, r?.end.row ?? 0);
  }
}
function editorKeyDown(host, event) {
  let { editor } = host;
  if (event.isComposing) return;
  if (editor.assist.handleKey(event, editor.field)) {
    event.stopPropagation();
    return;
  }
  let state = editor.bridge.state(), ctrl = event.ctrlKey || event.metaKey;
  if (event.stopPropagation(), ctrl && !event.altKey && (event.key === ";" || event.key === ":")) {
    event.preventDefault();
    let time = event.shiftKey || event.key === ":";
    host.view.ctx.commands.run(time ? "edit.insert-time" : "edit.insert-date");
    return;
  }
  switch (event.key) {
    case "Enter":
      if (event.preventDefault(), event.altKey) {
        let input = editor.field.input, start = input.selectionStart ?? state.caret, end = input.selectionEnd ?? state.caret, text3 = `${input.value.slice(0, start)}
${input.value.slice(end)}`;
        editor.setText(text3, start + 1);
        return;
      }
      ctrl ? editor.commit("none", true) : editor.commit(event.shiftKey ? "up" : "down", false);
      return;
    case "Tab":
      event.preventDefault(), editor.commit(event.shiftKey ? "left" : "right", false);
      return;
    case "Escape":
      event.preventDefault(), editor.cancel();
      return;
    case "F2":
      event.preventDefault(), editor.point.reset(), editor.setMode(state.mode === "edit" ? "enter" : "edit");
      return;
    case "F4": {
      event.preventDefault();
      let next = toggleAbsolute(
        state.text,
        editor.field.input.selectionEnd ?? state.caret,
        state.r1c1 ? state.address : void 0
      );
      next && editor.setText(next.text, next.caret);
      return;
    }
  }
  let nav = navigationKey(event);
  if (!(!nav || state.mode === "edit" || event.altKey)) {
    if (editor.point.move(nav, event.shiftKey)) {
      event.preventDefault();
      return;
    }
    state.mode === "enter" && ARROWS[event.key] && (event.preventDefault(), editor.commit("none", false) && host.selection.move(nav, false));
  }
}
function menuKindFor(view) {
  let ranges = view.ctx.selection.get().ranges;
  return ranges.length && ranges.every(
    (r) => r.start.col === 0 && r.end.col === MAX_COL && !(r.start.row === 0 && r.end.row === MAX_ROW)
  ) ? "row" : ranges.length && ranges.every(
    (r) => r.start.row === 0 && r.end.row === MAX_ROW && !(r.start.col === 0 && r.end.col === MAX_COL)
  ) ? "col" : "cell";
}
function hiddenInSelection(view, axis) {
  let ranges = view.ctx.selection.get().ranges, m = view.metrics;
  for (let r of ranges) {
    let from = axis === "row" ? r.start.row : r.start.col, to = Math.min(axis === "row" ? r.end.row : r.end.col, from + 2e3);
    for (let i = from; i <= to; i++)
      if (axis === "row" ? m.isRowHidden(i) : m.isColHidden(i)) return true;
  }
  return false;
}
function openGridMenu(view, kind, x, y, refocus) {
  let ctx = view.ctx, menu2 = kind === "col" ? "column" : kind, build = () => menuEntries(ctx, {
    kind: menu2,
    sheet: view.sheetIndex(),
    ...kind === "cell" ? {} : { hiddenInSelection: hiddenInSelection(view, kind) }
  });
  openContextMenu(ctx, build(), x, y, {
    restoreFocus: refocus,
    offer: { input: { kind: menu2, sheet: view.sheetIndex() }, build },
    ...hostMenu(ctx, menu2, view.sheetIndex())
  });
}
function openMenuAtActive(view, refocus) {
  let box = view.geometry.rangeBox(view.activeRange()), rect = view.view.getBoundingClientRect();
  openGridMenu(
    view,
    menuKindFor(view),
    rect.left + box.x + box.w / 2,
    rect.top + box.y + box.h,
    refocus
  );
}
function wireMenus(view, refocus) {
  let onMenu = (event) => {
    if (event.target.closest(".xg-editor-host.xg-editing, .xg-popup")) return;
    event.preventDefault();
    let hit = view.hitClient(event.clientX, event.clientY), kind = hit.area === "row-header" ? "row" : hit.area === "col-header" ? "col" : "cell";
    if (kind !== "cell" && menuKindFor(view) !== kind && !view.ctx.selection.get().ranges.some(
      (r) => kind === "row" ? hit.row >= r.start.row && hit.row <= r.end.row : hit.col >= r.start.col && hit.col <= r.end.col
    )) {
      let range2 = kind === "row" ? { start: { row: hit.row, col: 0 }, end: { row: hit.row, col: MAX_COL } } : { start: { row: 0, col: hit.col }, end: { row: MAX_ROW, col: hit.col } };
      view.ctx.selection.set({
        sheet: view.sheetIndex(),
        active: range2.start,
        anchor: range2.start,
        ranges: [range2]
      });
    }
    openGridMenu(view, kind, event.clientX, event.clientY, refocus);
  };
  return view.view.addEventListener("contextmenu", onMenu), () => view.view.removeEventListener("contextmenu", onMenu);
}
function resizeTargets(view, axis, index) {
  let ranges = view.ctx.selection.get().ranges, out = /* @__PURE__ */ new Set();
  for (let r of ranges) {
    let full = axis === "col" ? r.start.row === 0 && r.end.row === MAX_ROW : r.start.col === 0 && r.end.col === MAX_COL, from = axis === "col" ? r.start.col : r.start.row, to = axis === "col" ? r.end.col : r.end.row;
    if (full && index >= from && index <= to && to - from < 5e3)
      for (let i = from; i <= to; i++) out.add(i);
  }
  return out.has(index) ? [...out].sort((a, b) => a - b) : [index];
}
function toFileSize(view, axis, px) {
  let factor = view.metrics.zoom / 100, base = Math.max(0, px / factor);
  return axis === "col" ? pixelsToColumnWidth(base) : Math.round(base * 0.75 * 4) / 4;
}
function startHeaderResize(view, axis, index, event) {
  let session = view.ctx.session();
  if (!session) return;
  event.preventDefault();
  let g = view.geometry, start = axis === "col" ? g.colX(index) : g.rowY(index), guide = h(view.doc, "div", "xg-resize-guide");
  view.view.append(guide);
  let size = axis === "col" ? view.metrics.colWidth(index) : view.metrics.rowHeight(index), draw = () => {
    axis === "col" ? (place(guide, start + size - 1, 0, 0, g.height), guide.style.borderLeftWidth = "1px") : (place(guide, 0, start + size - 1, g.width, 0), guide.style.borderTopWidth = "1px");
  };
  draw();
  let target52 = view.view;
  target52.setPointerCapture?.(event.pointerId);
  let move = (e) => {
    let { x, y } = view.clientToView(e.clientX, e.clientY);
    size = Math.max(0, Math.round((axis === "col" ? x : y) - start)), draw(), guide.title = String(toFileSize(view, axis, size));
  }, up = (e) => {
    target52.removeEventListener("pointermove", move, true), target52.removeEventListener("pointerup", up, true), target52.releasePointerCapture?.(e.pointerId), guide.remove();
    let indices = resizeTargets(view, axis, index), sheet = view.sheetIndex();
    size <= 0 ? session.setHidden(sheet, axis, indices, true) : axis === "col" ? session.setColumnWidth(sheet, indices, toFileSize(view, "col", size)) : session.setRowHeight(sheet, indices, toFileSize(view, "row", size));
  };
  target52.addEventListener("pointermove", move, true), target52.addEventListener("pointerup", up, true);
}
function autoFit(view, axis, index) {
  let session = view.ctx.session(), workbook = view.workbook();
  if (!session || !workbook) return;
  let sheet = view.sheetIndex(), indices = resizeTargets(view, axis, index);
  if (axis === "row") {
    session.setRowHeight(sheet, indices, "auto");
    return;
  }
  session.batch("AutoFit Column Width", () => {
    for (let col of indices) {
      let width = autoFitColumnWidth(
        sheet,
        workbook,
        col,
        (text3, font) => view.measurer.measureFont(text3, font)
      );
      session.setColumnWidth(sheet, [col], width);
    }
  });
}
function fillTarget(source, at) {
  let s = normalizeRange(source), down = at.row - s.end.row, up = s.start.row - at.row, right = at.col - s.end.col, left = s.start.col - at.col, vertical = Math.max(down, up), horizontal = Math.max(right, left);
  if (!(vertical <= 0 && horizontal <= 0))
    return vertical >= horizontal ? down > 0 ? { start: s.start, end: { row: at.row, col: s.end.col } } : { start: { row: at.row, col: s.start.col }, end: s.end } : right > 0 ? { start: s.start, end: { row: s.end.row, col: at.col } } : { start: { row: s.start.row, col: at.col }, end: s.end };
}
function wirePointer(host) {
  let { view, selection, editor } = host, el4 = view.view, drag, autoscroll, touch, stopAutoscroll = () => {
    autoscroll && clearInterval(autoscroll), autoscroll = void 0;
  }, clampedHit = (x, y) => {
    let g = view.geometry, cx = Math.min(Math.max(x, g.headerW + 1), g.width - 2), cy = Math.min(Math.max(y, g.headerH + 1), g.height - 2);
    return { area: "cell", row: g.rowAtY(cy), col: g.colAtX(cx) };
  }, track = (x, y) => {
    if (!drag) return;
    let sheet = view.sheet(), hit = clampedHit(x, y), at = { row: hit.row, col: hit.col };
    if (drag.last && drag.last.row === at.row && drag.last.col === at.col) return;
    drag.last = at;
    let current = selection.get();
    if (drag.kind === "cells") selection.set(extendSelection(current, sheet, at));
    else if (drag.kind === "rows") selection.rows(drag.anchor.row, at.row);
    else if (drag.kind === "cols") selection.cols(drag.anchor.col, at.col);
    else if (drag.kind === "point") editor.point.pointRange(drag.anchor, at);
    else if (drag.kind === "fill") {
      let source = current.ranges[current.ranges.length - 1];
      view.overlay.fillPreview = source ? fillTarget(source, at) : void 0, view.schedule();
    }
  }, edgeScroll = (x, y) => {
    let g = view.geometry, dx = x < g.headerW + g.frozenW ? -1 : x > g.width ? 1 : 0, dy = y < g.headerH + g.frozenH ? -1 : y > g.height ? 1 : 0, scrollX = drag?.kind !== "rows" ? dx : 0, scrollY = drag?.kind !== "cols" ? dy : 0;
    stopAutoscroll(), !(!scrollX && !scrollY) && (autoscroll = setInterval(() => {
      view.scroller.scrollLeft += scrollX * 24, view.scroller.scrollTop += scrollY * 20, view.paint(), track(x, y);
    }, 40));
  }, onDown = (event) => {
    let target52 = event.target;
    if (target52.closest(".xg-editor-host, .xg-obj, .xg-dd, .xg-popup, .xg-assist")) return;
    let { x, y } = view.clientToView(event.clientX, event.clientY), g = view.geometry, hit = g.hit(x, y);
    if (event.pointerType === "touch") {
      touch = { x: event.clientX, y: event.clientY, id: event.pointerId };
      return;
    }
    if (event.button === 2) {
      hit.area === "cell" && setSelectionPane(view.sheet(), g.paneAt(x, y)), hit.area === "cell" && !inSelection2(selection.get().ranges, hit) && selection.cellAt(hit), editor.focus();
      return;
    }
    if (event.button !== 0 || (event.preventDefault(), hit.area === "cell" && host.inking?.(event))) return;
    let sheet = view.sheet(), editable = !view.ctx.readOnly();
    if (target52.closest('[data-handle="fill"]') && editable) {
      drag = { kind: "fill", anchor: selection.get().active, pointer: event.pointerId, x, y }, el4.setPointerCapture?.(event.pointerId);
      return;
    }
    if (hit.area === "col-header" || hit.area === "row-header") {
      let border = hit.area === "col-header" ? g.colBorderAt(x) : g.rowBorderAt(y);
      if (border !== void 0 && editable && !editor.editing) {
        startHeaderResize(view, hit.area === "col-header" ? "col" : "row", border, event);
        return;
      }
    }
    if (editor.editing) {
      if (hit.area === "cell" && editor.point.canPoint()) {
        drag = {
          kind: "point",
          anchor: { row: hit.row, col: hit.col },
          pointer: event.pointerId,
          x,
          y
        }, editor.point.pointRange(drag.anchor, drag.anchor), el4.setPointerCapture?.(event.pointerId);
        return;
      }
      if (!editor.commit("none", false)) return;
    }
    editor.focus(), setSelectionPane(sheet, g.paneAt(x, y));
    let ctrl = event.ctrlKey || event.metaKey;
    if (hit.area === "corner") return selection.all();
    if (hit.area === "col-header") {
      let anchorCol = event.shiftKey ? selection.get().anchor.col : hit.col;
      selection.cols(anchorCol, hit.col, ctrl), drag = { kind: "cols", anchor: { row: 0, col: anchorCol }, pointer: event.pointerId, x, y };
    } else if (hit.area === "row-header") {
      let anchorRow = event.shiftKey ? selection.get().anchor.row : hit.row;
      selection.rows(anchorRow, hit.row, ctrl), drag = { kind: "rows", anchor: { row: anchorRow, col: 0 }, pointer: event.pointerId, x, y };
    } else if (hit.area === "cell") {
      let at = { row: hit.row, col: hit.col };
      if (ctrl && view.sheet() && host.followLink(at.row, at.col)) return;
      let current = selection.get();
      event.shiftKey ? selection.set(extendSelection(current, sheet, at)) : ctrl ? selection.set(addRange(current, sheet, at)) : selection.set(selectCell(view.sheetIndex(), sheet, at)), drag = { kind: "cells", anchor: at, pointer: event.pointerId, x, y };
    } else return;
    el4.setPointerCapture?.(event.pointerId);
  }, onMove = (event) => {
    let { x, y } = view.clientToView(event.clientX, event.clientY);
    if (!drag) {
      let g = view.geometry, hit = g.hit(x, y), editable = !view.ctx.readOnly(), colBorder = editable && hit.area === "col-header" && g.colBorderAt(x) !== void 0, rowBorder = editable && hit.area === "row-header" && g.rowBorderAt(y) !== void 0;
      el4.classList.toggle("xg-col-resize", colBorder), el4.classList.toggle("xg-row-resize", rowBorder);
      return;
    }
    event.pointerId === drag.pointer && (drag.x = x, drag.y = y, track(x, y), edgeScroll(x, y));
  }, onUp = (event) => {
    if (touch && event.pointerId === touch.id) {
      let moved = Math.hypot(event.clientX - touch.x, event.clientY - touch.y) > 8;
      if (touch = void 0, moved) return;
      let hit = view.hitClient(event.clientX, event.clientY);
      if (hit.area !== "cell" || editor.editing && editor.point.pointRange(hit, hit) || editor.editing && !editor.commit("none", false)) return;
      let { x, y } = view.clientToView(event.clientX, event.clientY);
      setSelectionPane(view.sheet(), view.geometry.paneAt(x, y)), selection.cellAt(hit), editor.focus();
      return;
    }
    if (!drag || event.pointerId !== drag.pointer) return;
    stopAutoscroll();
    let finished = drag;
    if (drag = void 0, el4.releasePointerCapture?.(event.pointerId), finished.kind === "fill") {
      let target52 = view.overlay.fillPreview;
      view.overlay.fillPreview = void 0;
      let source = selection.get().ranges[selection.get().ranges.length - 1];
      target52 && source && host.fill(source, target52), view.schedule();
    }
    finished.kind === "point" && editor.focus();
  }, onDblClick = (event) => {
    if (event.target.closest(".xg-editor-host, .xg-obj, .xg-popup")) return;
    let { x, y } = view.clientToView(event.clientX, event.clientY), g = view.geometry, hit = g.hit(x, y);
    if (!view.ctx.readOnly()) {
      if (hit.area === "col-header") {
        let col = g.colBorderAt(x);
        col !== void 0 && autoFit(view, "col", col);
        return;
      }
      if (hit.area === "row-header") {
        let row2 = g.rowBorderAt(y);
        row2 !== void 0 && autoFit(view, "row", row2);
        return;
      }
      hit.area === "cell" && !editor.editing && editor.begin({ mode: "edit" });
    }
  };
  return el4.addEventListener("pointerdown", onDown), el4.addEventListener("pointermove", onMove), el4.addEventListener("pointerup", onUp), el4.addEventListener("pointercancel", onUp), el4.addEventListener("dblclick", onDblClick), () => {
    stopAutoscroll(), el4.removeEventListener("pointerdown", onDown), el4.removeEventListener("pointermove", onMove), el4.removeEventListener("pointerup", onUp), el4.removeEventListener("pointercancel", onUp), el4.removeEventListener("dblclick", onDblClick);
  };
}
var inSelection2 = (ranges, at) => ranges.some(
  (r) => at.row >= r.start.row && at.row <= r.end.row && at.col >= r.start.col && at.col <= r.end.col
);
var GridSelection = class {
  #view;
  constructor(view) {
    this.#view = view;
  }
  get() {
    return this.#view.ctx.selection.get();
  }
  /** Replaces the selection; `reveal` scrolls a cell into view. */
  set(next, reveal) {
    this.#view.ctx.selection.set(next), reveal && this.#view.reveal(reveal.row, reveal.col);
  }
  /** Visible rows per page in the scrolling pane (PageUp/PageDown). */
  pageRows() {
    let g = this.#view.geometry, rowH = this.#view.metrics.rowHeight(this.get().active.row) || 20;
    return Math.max(1, Math.floor((g.cellsH - g.frozenH) / rowH) - 1);
  }
  cellAt(at) {
    let view = this.#view, clamped = clampAddress(at);
    this.set(selectCell(view.sheetIndex(), view.sheet(), clamped), clamped);
  }
  /** Arrow-like movement; with `extend` the moving corner moves and the active cell stays. */
  move(key, extend) {
    let view = this.#view, sheet = view.sheet();
    if (!sheet) return;
    let selection = this.get();
    if (extend) {
      let from2 = movingEnd(selection), to2 = navigate(sheet, from2, key, this.pageRows());
      this.set(extendSelection(selection, sheet, to2), to2);
      return;
    }
    let range2 = view.activeRange(), from = selection.active;
    key === "down" || key === "ctrlDown" ? from = { row: range2.end.row, col: from.col } : (key === "right" || key === "ctrlRight") && (from = { row: from.row, col: range2.end.col });
    let to = navigate(sheet, from, key, this.pageRows());
    this.cellAt(to);
  }
  /** Enter / Tab: walk the selection when it has several cells, else move one cell. */
  advance(direction) {
    let next = moveWithinSelection(this.get(), direction);
    if (next) {
      this.set(next, next.active);
      return;
    }
    this.move(direction, false);
  }
  rows(r1, r2, add = false) {
    let selection = this.get(), range2 = rowsRange(r1, r2), active2 = { row: Math.min(r1, r2), col: this.firstVisibleCol() }, anchor = { row: r1, col: 0 };
    this.#replace(selection, range2, active2, anchor, add);
  }
  cols(c1, c2, add = false) {
    let selection = this.get(), range2 = colsRange(c1, c2), active2 = { row: this.firstVisibleRow(), col: Math.min(c1, c2) }, anchor = { row: 0, col: c1 };
    this.#replace(selection, range2, active2, anchor, add);
  }
  all() {
    let active2 = { row: this.firstVisibleRow(), col: this.firstVisibleCol() };
    this.set({
      sheet: this.#view.sheetIndex(),
      active: active2,
      anchor: { row: 0, col: 0 },
      ranges: [ALL_RANGE]
    });
  }
  #replace(selection, range2, active2, anchor, add) {
    this.set({
      sheet: this.#view.sheetIndex(),
      active: active2,
      anchor,
      ranges: add ? [...selection.ranges, range2] : [range2]
    });
  }
  firstVisibleRow() {
    let g = this.#view.geometry;
    return g.fRows > 0 ? 0 : this.#view.metrics.rowAt(g.scrollTop);
  }
  firstVisibleCol() {
    let g = this.#view.geometry;
    return g.fCols > 0 ? 0 : this.#view.metrics.colAt(g.scrollLeft);
  }
};

// src/xlsx/grid/sparkline.ts
var SVG2 = "http://www.w3.org/2000/svg", fixed = (n) => String(Math.round(n * 100) / 100);
function svgElement(doc, tag, attrs) {
  let node = doc.createElementNS(SVG2, tag);
  for (let [name, value] of Object.entries(attrs)) node.setAttribute(name, value);
  return node;
}
function sparklineSvg(doc, view, w, h2, zoom) {
  let scale = zoom / 100, stroke = Math.max(0.5, view.lineWeightPt * (96 / 72) * scale), radius = view.markers.length ? Math.max(1.5 * scale, stroke * 1.25) : 0, padX = 2 * scale + (view.type === "line" ? Math.max(radius, stroke / 2) : 0), padY = 2 * scale + (view.type === "line" ? Math.max(radius, stroke / 2) : 0), innerW = Math.max(0, w - 2 * padX), innerH = Math.max(0, h2 - 2 * padY), px = (x) => padX + x * innerW, py = (y) => padY + y * innerH, svg = svgElement(doc, "svg", {
    class: "xg-spark",
    width: fixed(w),
    height: fixed(h2),
    "aria-hidden": "true"
  });
  view.axis && svg.append(
    svgElement(doc, "line", {
      x1: fixed(padX),
      x2: fixed(padX + innerW),
      y1: fixed(py(view.axis.y)),
      y2: fixed(py(view.axis.y)),
      stroke: view.axis.color,
      "stroke-width": fixed(Math.max(1, scale)),
      "shape-rendering": "crispEdges"
    })
  );
  for (let column of view.columns) {
    let height = Math.max(1, column.h * innerH), top = column.h * innerH < 1 && column.y >= 0.5 ? py(column.y) - 1 : py(column.y);
    svg.append(
      svgElement(doc, "rect", {
        x: fixed(px(column.x)),
        y: fixed(top),
        width: fixed(Math.max(1, column.w * innerW)),
        height: fixed(height),
        fill: column.color
      })
    );
  }
  for (let line of view.lines)
    line.length !== 1 && svg.append(
      svgElement(doc, "polyline", {
        points: line.map((p) => `${fixed(px(p.x))},${fixed(py(p.y))}`).join(" "),
        fill: "none",
        stroke: view.color,
        "stroke-width": fixed(stroke),
        "stroke-linejoin": "round",
        "stroke-linecap": "round"
      })
    );
  for (let marker of view.markers)
    svg.append(
      svgElement(doc, "circle", {
        cx: fixed(px(marker.x)),
        cy: fixed(py(marker.y)),
        r: fixed(radius),
        fill: marker.color
      })
    );
  return svg;
}

// src/xlsx/grid/cell-layer.ts
var LINKED_DATA_PATHS = {
  stocks: SHEET_ICONS.chartLine,
  geography: SHEET_ICONS.linkedGeography,
  generic: SHEET_ICONS.evaluateFormula
}, pictureUrls = /* @__PURE__ */ new WeakMap();
function releasePicture(node) {
  let entry = pictureUrls.get(node);
  entry && (node.ownerDocument.defaultView?.URL.revokeObjectURL(entry.url), pictureUrls.delete(node));
}
function sameFont(a, b) {
  return a === b || a.family === b.family && a.sizePx === b.sizePx && a.bold === b.bold && a.italic === b.italic && a.underline === b.underline && a.strike === b.strike && a.color === b.color && a.vertAlign === b.vertAlign;
}
function sameEdge(a, b) {
  return a === b || a !== void 0 && b !== void 0 && a.widthPx === b.widthPx && a.style === b.style && a.color === b.color;
}
function sameBorders(a, b) {
  return a === b || sameEdge(a.top, b.top) && sameEdge(a.right, b.right) && sameEdge(a.bottom, b.bottom) && sameEdge(a.left, b.left) && sameEdge(a.diagonalUp, b.diagonalUp) && sameEdge(a.diagonalDown, b.diagonalDown);
}
function sameFill(a, b) {
  return a === b ? true : !a || !b ? false : "background" in a ? "background" in b && a.background === b.background : "gradient" in a ? "gradient" in b && a.gradient === b.gradient : "pattern" in b && a.pattern === b.pattern && a.fg === b.fg && a.bg === b.bg;
}
function sameDataBar(a, b) {
  return a === b ? true : !a || !b ? false : a.fraction === b.fraction && a.start === b.start && a.color === b.color && a.negative === b.negative && a.gradient === b.gradient && a.direction === b.direction && a.borderColor === b.borderColor && a.axis?.fraction === b.axis?.fraction && a.axis?.color === b.axis?.color;
}
function sameIcon(a, b) {
  return a === b || a !== void 0 && b !== void 0 && a.set === b.set && a.index === b.index;
}
function sameView(a, b) {
  if (a === b) return true;
  if (a.text !== b.text || a.title !== b.title || a.hAlign !== b.hAlign || a.vAlign !== b.vAlign || a.wrap !== b.wrap || a.shrink !== b.shrink || a.indentPx !== b.indentPx || a.rotation !== b.rotation || a.verticalText !== b.verticalText || a.isNumber !== b.isNumber || a.generalValue !== b.generalValue || a.overflow !== b.overflow || a.hasComment !== b.hasComment || a.hasHyperlink !== b.hasHyperlink || a.validationList !== b.validationList || a.isError !== b.isError || a.linkedData !== b.linkedData || a.sparkline !== b.sparkline || a.numberFill !== b.numberFill || a.picture !== b.picture && (!a.picture || !b.picture || a.picture.bytes !== b.picture.bytes || a.picture.altText !== b.picture.altText || a.picture.sizing !== b.picture.sizing || a.picture.width !== b.picture.width || a.picture.height !== b.picture.height))
    return false;
  if (a.rich !== b.rich) {
    if (!a.rich || !b.rich || a.rich.length !== b.rich.length) return false;
    for (let i = 0; i < a.rich.length; i++) {
      let ra = a.rich[i], rb = b.rich[i];
      if (ra.text !== rb.text || !sameFont(ra.font, rb.font)) return false;
    }
  }
  return sameFont(a.font, b.font) && sameFill(a.fill, b.fill) && sameBorders(a.borders, b.borders) && sameDataBar(a.dataBar, b.dataBar) && sameIcon(a.icon, b.icon);
}
function samePaint(a, b) {
  return a !== void 0 && a.x === b.x && a.y === b.y && a.w === b.w && a.h === b.h && a.textLeft === b.textLeft && a.textWidth === b.textWidth && a.fontScale === b.fontScale && a.errorMark === b.errorMark && a.overflowing === b.overflowing && a.merged === b.merged && a.text === b.text && sameView(a.view, b.view);
}
var CellLayer = class {
  element;
  #doc;
  #nodes = /* @__PURE__ */ new Map();
  #pool = [];
  constructor(doc) {
    this.#doc = doc, this.element = h(doc, "div", "xg-cells");
  }
  get size() {
    return this.#nodes.size;
  }
  /** Paints `items`; nodes not in the list go back to the pool. */
  render(items2, zoom) {
    let keep = /* @__PURE__ */ new Set();
    for (let item of items2) {
      keep.add(item.key);
      let node = this.#nodes.get(item.key);
      node || (node = this.#pool.pop() ?? h(this.#doc, "div", "xg-c"), this.#nodes.set(item.key, node), node.parentNode !== this.element && this.element.append(node), node.hidden = false), (node.xgZoom !== zoom || !samePaint(node.xgItem, item)) && paintCell(this.#doc, node, item, zoom), node.xgItem = item, node.xgZoom = zoom;
    }
    for (let [key, node] of this.#nodes)
      keep.has(key) || (this.#nodes.delete(key), releasePicture(node), node.hidden = true, node.xgItem = void 0, this.#pool.length < 1600 ? this.#pool.push(node) : node.remove());
  }
  nodeAt(row2, col) {
    return this.#nodes.get(`${row2}:${col}`);
  }
  clear() {
    this.render([], 100);
  }
};
function paintText(doc, box, item, zoom) {
  let { view } = item, font = view.font, style2 = box.style;
  style2.left = `${item.textLeft}px`, style2.width = `${item.textWidth}px`, style2.font = cssFont(font, zoom * item.fontScale), style2.color = font.color;
  let rich = !!view.rich?.length && item.text === view.text;
  style2.textDecoration = rich ? "none" : textDecoration(font), style2.justifyContent = justify(view.hAlign), style2.alignItems = alignItems(view.vAlign), style2.textAlign = textAlign(view.hAlign), style2.whiteSpace = view.wrap ? "pre-wrap" : "pre";
  let pad = Math.max(1, Math.round(2 * (zoom / 100))), indent = pad + view.indentPx * (zoom / 100);
  style2.paddingLeft = `${view.hAlign === "left" || view.hAlign === "distributed" ? indent : pad}px`, style2.paddingRight = `${view.hAlign === "right" ? indent : pad}px`, box.classList.toggle("xg-wrap", view.wrap), box.classList.toggle("xg-vert", !!view.verticalText), box.classList.toggle("xg-over", item.overflowing);
  let span = h(doc, "span", "xg-tx");
  if (view.rotation && (span.style.transform = `rotate(${-view.rotation}deg)`), font.vertAlign && (span.style.verticalAlign = font.vertAlign === "super" ? "super" : "sub"), rich)
    for (let run of view.rich) {
      let part = h(doc, "span");
      part.textContent = run.text, part.style.font = cssFont(run.font, zoom * item.fontScale), part.style.color = run.font.color, part.style.textDecoration = textDecoration(run.font), run.font.vertAlign && (part.style.verticalAlign = run.font.vertAlign === "super" ? "super" : "sub"), span.append(part);
    }
  else span.textContent = item.text;
  box.replaceChildren(span);
}
function paintBorders(doc, node, item) {
  let b = item.view.borders;
  if (!hasBorders(b)) return;
  let box = h(doc, "div", "xg-b");
  box.style.width = `${item.w + 1}px`, box.style.height = `${item.h + 1}px`, b.top && (box.style.borderTop = edgeCss(b.top)), b.right && (box.style.borderRight = edgeCss(b.right)), b.bottom && (box.style.borderBottom = edgeCss(b.bottom)), b.left && (box.style.borderLeft = edgeCss(b.left)), node.append(box);
  let diagonal = diagonalSvg(b, item.w, item.h);
  if (diagonal) {
    let svg = svgNode(doc, diagonal);
    svg.setAttribute("class", "xg-diag"), node.append(svg);
  }
}
function paintCell(doc, node, item, zoom) {
  let { view } = item, style2 = node.style;
  style2.left = `${item.x}px`, style2.top = `${item.y}px`, style2.width = `${item.w}px`, style2.height = `${item.h}px`;
  let fill = fillPaint(view.fill);
  style2.backgroundColor = fill?.background ?? (item.merged ? "var(--xve-sheet-bg, var(--office-paper, #fff))" : ""), style2.backgroundImage = fill?.image ?? "", node.className = `xg-c${item.overflowing ? " xg-c-over" : ""}${view.hasHyperlink ? " xg-link" : ""}${item.merged ? " xg-merged" : ""}`;
  let picture = view.picture, previousPicture = pictureUrls.get(node);
  previousPicture?.bytes !== picture?.bytes && releasePicture(node), node.replaceChildren();
  let urlApi = doc.defaultView?.URL;
  if (picture && urlApi?.createObjectURL) {
    let url = previousPicture?.bytes === picture.bytes ? previousPicture.url : pictureUrl(picture.bytes, picture.mimeType, (blob) => urlApi.createObjectURL(blob));
    if (url) {
      pictureUrls.set(node, { bytes: picture.bytes, url });
      let image = doc.createElement("img");
      if (image.alt = picture.altText, image.src = url, image.decoding = "async", image.draggable = false, image.style.cssText = "position:absolute;inset:0;pointer-events:none;width:100%;height:100%;object-fit:contain", picture.sizing === 1 && (image.style.objectFit = "fill"), picture.sizing >= 2) {
        let scale2 = zoom / 100, ratio = picture.pixelWidth / picture.pixelHeight, width = picture.width ?? (picture.height ? picture.height * ratio : picture.pixelWidth), height = picture.height ?? (picture.width ? picture.width / ratio : picture.pixelHeight);
        image.style.width = `${width * scale2}px`, image.style.height = `${height * scale2}px`;
      }
      node.append(image);
    }
  }
  if (view.sparkline && node.append(sparklineSvg(doc, view.sparkline, item.w, item.h, zoom)), view.dataBar) {
    let bar = h(doc, "div", "xg-db"), width = Math.max(0, Math.min(1, view.dataBar.fraction)) * (item.w - 4);
    bar.style.width = `${width}px`;
    let color = view.dataBar.color, rtl = view.dataBar.direction === "rightToLeft";
    if (bar.style.left = view.dataBar.start === void 0 ? rtl ? "auto" : "2px" : `${2 + view.dataBar.start * (item.w - 4)}px`, bar.style.right = view.dataBar.start === void 0 && rtl ? "2px" : "auto", bar.style.background = view.dataBar.gradient === false ? color : `linear-gradient(${rtl ? 270 : 90}deg, ${color}, color-mix(in srgb, ${color} 15%, #fff))`, bar.style.border = view.dataBar.borderColor ? `1px solid ${view.dataBar.borderColor}` : "none", node.append(bar), view.dataBar.axis) {
      let axis = h(doc, "div", "xg-db-axis");
      axis.style.position = "absolute", axis.style.top = "1px", axis.style.bottom = "1px", axis.style.left = `${2 + view.dataBar.axis.fraction * (item.w - 4)}px`, axis.style.borderLeft = `1px dashed ${view.dataBar.axis.color}`, node.append(axis);
    }
  }
  if (view.icon) {
    let icon16 = svgNode(
      doc,
      iconSvg(view.icon.set, view.icon.index, Math.round(16 * (zoom / 100)))
    );
    icon16.setAttribute("class", "xg-ic"), node.append(icon16);
  }
  let scale = zoom / 100;
  if (view.linkedData) {
    let kind = view.linkedData.kind ?? "generic", size = String(Math.round(16 * scale)), badge = createIconSvg(doc);
    badge.classList.add("xg-data-badge"), badge.dataset.kind = kind, badge.setAttribute("width", size), badge.setAttribute("height", size), badge.setAttribute("viewBox", "0 0 20 20"), view.icon && (badge.style.left = `${2 + 20 * scale}px`);
    let path = doc.createElementNS(badge.namespaceURI, "path");
    path.setAttribute("d", LINKED_DATA_PATHS[kind] ?? ""), badge.append(path), node.append(badge);
  }
  if (item.text) {
    let box = h(doc, "div", "xg-t");
    paintText(doc, box, item, zoom);
    let slots2 = +!!view.linkedData + +!!(view.icon && (view.linkedData || view.hAlign !== "right"));
    slots2 && (box.style.paddingLeft = `${slots2 * 20 * scale}px`), node.append(box);
  }
  paintBorders(doc, node, item), view.hasComment && node.append(h(doc, "div", "xg-cm")), item.errorMark && node.append(h(doc, "div", "xg-er"));
}

// src/xlsx/grid/gridlines.ts
var GridlineLayer = class {
  element;
  #doc;
  #lines = [];
  constructor(doc) {
    this.#doc = doc, this.element = h(doc, "div", "xg-lines");
  }
  render(metrics, rows, cols, visible) {
    if (this.element.hidden = !visible, !visible || !rows.length || !cols.length) {
      for (let line2 of this.#lines) line2.hidden = true;
      return;
    }
    let first = rows[0] ?? 0, last = rows[rows.length - 1] ?? first, left = metrics.colLeft(cols[0] ?? 0), right = metrics.colLeft((cols[cols.length - 1] ?? 0) + 1), top = metrics.rowTop(first), bottom = metrics.rowTop(last + 1), i = 0, line = (x, y, w, hgt, vertical) => {
      let node = this.#lines[i];
      node || (node = h(this.#doc, "div"), this.#lines.push(node), this.element.append(node)), node.className = vertical ? "xg-gl xg-gl-v" : "xg-gl xg-gl-h", node.hidden = false, node.style.cssText = `left:${x}px;top:${y}px;width:${w}px;height:${hgt}px`, i++;
    };
    for (let col of cols) line(metrics.colLeft(col + 1) - 1, top, 1, bottom - top, true);
    for (let row2 of rows) line(left, metrics.rowTop(row2 + 1) - 1, right - left, 1, false);
    for (let j = i; j < this.#lines.length; j++) {
      let node = this.#lines[j];
      node && (node.hidden = true);
    }
  }
};
var SPLIT_BAR = 5;
function paintChrome(nodes, g, metrics, vis, selection, layoutChanged, headersChanged, numericColumns) {
  let show = g.headerW > 0, font = Math.max(6, Math.round(11 * (metrics.zoom / 100))), colState = (c) => colSelected(selection, c), rowState = (r) => rowSelected(selection, r), fw = Math.min(g.frozenW, g.cellsW), fh = Math.min(g.frozenH, g.cellsH), { colHeaders, rowHeaders } = nodes, panes4 = [
    [colHeaders.frozen, g.headerW, 0, fw, g.headerH, vis.frozenCols, g.fixedOx, "col"],
    [colHeaders.scroll, g.headerW + fw, 0, g.cellsW - fw, g.headerH, vis.cols, g.mainOx, "col"],
    [rowHeaders.frozen, 0, g.headerH, g.headerW, fh, vis.frozenRows, g.fixedOy, "row"],
    [rowHeaders.scroll, 0, g.headerH + fh, g.headerW, g.cellsH - fh, vis.rows, g.mainOy, "row"]
  ];
  for (let [pane, x, y, w, hgt, indices, offset, axis] of panes4)
    layoutChanged && (pane.box.hidden = !show || w <= 0 || hgt <= 0, pane.box.hidden || (place(pane.box, x, y, w, hgt), axis === "col" ? pane.layer.element.style.height = `${hgt}px` : pane.layer.element.style.width = `${w}px`)), !pane.box.hidden && (pane.layer.element.style.transform = axis === "col" ? `translate3d(${-offset}px,0,0)` : `translate3d(0,${-offset}px,0)`, headersChanged && pane.layer.render(
      metrics,
      indices,
      axis === "col" ? colState : rowState,
      font,
      numericColumns
    ));
  if (!layoutChanged) return;
  nodes.corner.hidden = !show, show && place(nodes.corner, 0, 0, g.headerW, g.headerH);
  let rowsFixed = g.split ? g.split.y > 0 : g.fRows > 0, colsFixed = g.split ? g.split.x > 0 : g.fCols > 0;
  for (let bar of [nodes.freezeH, nodes.freezeV]) bar.classList.toggle("xg-split-bar", !!g.split);
  nodes.freezeH.hidden = !rowsFixed, nodes.freezeV.hidden = !colsFixed;
  let t = g.split ? SPLIT_BAR : 1, o = g.split ? Math.floor(SPLIT_BAR / 2) : 1;
  rowsFixed && place(nodes.freezeH, 0, g.headerH + g.frozenH - o, g.width, t), colsFixed && place(nodes.freezeV, g.headerW + g.frozenW - o, 0, t, g.height);
}
var HeaderLayer = class {
  element;
  #doc;
  #axis;
  #nodes = /* @__PURE__ */ new Map();
  #pool = [];
  constructor(doc, axis) {
    this.#doc = doc, this.#axis = axis, this.element = h(doc, "div", `xg-hdr-plane xg-hdr-${axis}`);
  }
  render(metrics, indices, state, fontPx, numericColumns = false) {
    let keep = /* @__PURE__ */ new Set(), row2 = this.#axis === "row";
    for (let index of indices) {
      keep.add(index);
      let node = this.#nodes.get(index);
      node || (node = this.#pool.pop() ?? h(this.#doc, "div", "xg-hd"), node.hidden = false, node.parentNode !== this.element && this.element.append(node), this.#nodes.set(index, node), node.xgSig = void 0);
      let pos = row2 ? metrics.rowTop(index) : metrics.colLeft(index), size = row2 ? metrics.rowHeight(index) : metrics.colWidth(index), st = state(index), label = row2 || numericColumns ? String(index + 1) : columnLabel(index), sig = `${pos},${size},${st},${fontPx},${label}`;
      node.xgSig !== sig && (node.xgSig = sig, node.className = `xg-hd${st === "part" ? " xg-hd-sel" : st === "full" ? " xg-hd-full" : ""}`, node.style.cssText = row2 ? `top:${pos}px;height:${size}px;font-size:max(6px,calc(var(--office-font-size-xs,11px) * ${fontPx / 11}))` : `left:${pos}px;width:${size}px;font-size:max(6px,calc(var(--office-font-size-xs,11px) * ${fontPx / 11}))`, node.textContent = label, node.dataset.index = String(index));
    }
    for (let [index, node] of this.#nodes)
      keep.has(index) || (this.#nodes.delete(index), node.hidden = true, node.xgSig = void 0, this.#pool.push(node));
  }
};
var sizeOf = (font) => Number(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? 14.67);
function estimateWidth(text3, font) {
  let size = sizeOf(font), bold = /\bbold\b/.test(font) ? 1.07 : 1, units = 0;
  for (let ch of text3)
    units += /[ilI.,:;'|!]/.test(ch) ? 0.28 : /[mwMW@]/.test(ch) ? 0.85 : /[　-鿿]/.test(ch) ? 1 : 0.52;
  return units * size * bold;
}
function createTextMeasurer(doc) {
  let context, cache = /* @__PURE__ */ new Map(), metricsCache = /* @__PURE__ */ new Map(), ctx = () => {
    if (context !== void 0) return context;
    try {
      let isJsdom = typeof navigator < "u" && /jsdom/i.test(navigator.userAgent);
      context = !doc || isJsdom ? null : doc.createElement("canvas").getContext("2d");
    } catch {
      context = null;
    }
    return context;
  }, measure = (text3, font) => {
    if (!text3) return 0;
    let key = `${font}\0${text3}`, hit = cache.get(key);
    if (hit !== void 0) return hit;
    let c = ctx(), width;
    return c ? (c.font !== font && (c.font = font), width = c.measureText(text3).width) : width = estimateWidth(text3, font), cache.size > 5e4 && cache.clear(), cache.set(key, width), width;
  };
  return {
    measure,
    measureFont: (text3, font) => measure(text3, cssFont(font, 100)),
    fontMetrics: (font) => {
      let hit = metricsCache.get(font);
      if (hit) return hit;
      let c = ctx();
      if (!c) return;
      c.font !== font && (c.font = font);
      let result = c.measureText("Mg"), metrics = {
        ascent: result.fontBoundingBoxAscent,
        descent: result.fontBoundingBoxDescent
      };
      if (!(!Number.isFinite(metrics.ascent) || !Number.isFinite(metrics.descent) || metrics.ascent + metrics.descent <= 0))
        return metricsCache.size > 1e4 && metricsCache.clear(), metricsCache.set(font, metrics), metrics;
    },
    clear: () => {
      cache.clear(), metricsCache.clear();
    }
  };
}
function rectOf(metrics, range2, maxRow, maxCol) {
  let endRow = Math.min(range2.end.row, maxRow), endCol = Math.min(range2.end.col, maxCol), x = metrics.colLeft(range2.start.col), y = metrics.rowTop(range2.start.row);
  return { x, y, w: metrics.colLeft(endCol + 1) - x, h: metrics.rowTop(endRow + 1) - y };
}
var SelectionLayer = class {
  element;
  #doc;
  #shades = [];
  #refs = [];
  #outline;
  #active;
  #handle;
  #ants;
  #preview;
  constructor(doc) {
    this.#doc = doc, this.element = h(doc, "div", "xg-overlay"), this.#outline = h(doc, "div", "xg-outline"), this.#active = h(doc, "div", "xg-active"), this.#handle = h(doc, "div", "xg-handle", { "data-handle": "fill" }), this.#ants = h(doc, "div", "xg-ants"), this.#preview = h(doc, "div", "xg-fill-preview"), this.element.append(this.#outline, this.#active, this.#ants, this.#preview, this.#handle);
    for (let node of [this.#outline, this.#active, this.#ants, this.#preview, this.#handle])
      node.hidden = true;
  }
  #pooled(list, index, className) {
    let node = list[index];
    return node || (node = h(this.#doc, "div", className), list.push(node), this.element.insertBefore(node, this.#outline)), node.hidden = false, node;
  }
  render(metrics, state) {
    let { selection, maxRow, maxCol } = state, ranges = selection?.ranges ?? [], active2 = state.activeRange ? rectOf(metrics, state.activeRange, maxRow, maxCol) : void 0, i = 0;
    if (ranges.length > 1 || !ranges[0] || !isSingleCell(ranges[0]))
      for (let range2 of ranges) {
        let r = rectOf(metrics, range2, maxRow, maxCol), node = this.#pooled(this.#shades, i++, "xg-shade");
        place(node, r.x, r.y, r.w, r.h), node.style.clipPath = active2 ? cutout(r, active2) : "";
      }
    for (let j = i; j < this.#shades.length; j++) {
      let node = this.#shades[j];
      node && (node.hidden = true);
    }
    let last = ranges[ranges.length - 1], single2 = ranges.length === 1 && last;
    this.#outline.hidden = !single2;
    let handleAt;
    if (single2) {
      let r = rectOf(metrics, last, maxRow, maxCol);
      place(this.#outline, r.x - 1, r.y - 1, r.w + 1, r.h + 1), handleAt = r;
    }
    if (this.#active.hidden = !active2 || !!(single2 && last && isSingleCell(last)), active2 && !this.#active.hidden && place(this.#active, active2.x - 1, active2.y - 1, active2.w + 1, active2.h + 1), single2 && last && isSingleCell(last) && active2 && (place(this.#outline, active2.x - 1, active2.y - 1, active2.w + 1, active2.h + 1), handleAt = active2), this.#handle.hidden = !state.showHandle || !handleAt, handleAt && state.showHandle && place(this.#handle, handleAt.x + handleAt.w - 4, handleAt.y + handleAt.h - 4, 7, 7), this.#ants.hidden = !state.copyRange, state.copyRange) {
      let r = rectOf(metrics, state.copyRange, maxRow, maxCol);
      place(this.#ants, r.x - 1, r.y - 1, r.w + 1, r.h + 1);
    }
    if (this.#preview.hidden = !state.fillPreview, state.fillPreview) {
      let r = rectOf(metrics, state.fillPreview, maxRow, maxCol);
      place(this.#preview, r.x - 1, r.y - 1, r.w + 1, r.h + 1);
    }
    let k = 0;
    for (let ref of state.references ?? []) {
      let r = rectOf(metrics, ref.range, maxRow, maxCol), node = this.#pooled(this.#refs, k++, "xg-refbox");
      place(node, r.x - 1, r.y - 1, r.w + 1, r.h + 1), node.style.borderColor = ref.color, node.style.backgroundColor = `color-mix(in srgb, ${ref.color} 12%, transparent)`;
    }
    for (let j = k; j < this.#refs.length; j++) {
      let node = this.#refs[j];
      node && (node.hidden = true);
    }
  }
};
function cutout(outer, inner) {
  let x1 = inner.x - outer.x, y1 = inner.y - outer.y, x2 = x1 + inner.w, y2 = y1 + inner.h;
  return x2 <= 0 || y2 <= 0 || x1 >= outer.w || y1 >= outer.h ? "" : `polygon(evenodd, 0 0, ${outer.w}px 0, ${outer.w}px ${outer.h}px, 0 ${outer.h}px, 0 0, ${x1}px ${y1}px, ${x2}px ${y1}px, ${x2}px ${y2}px, ${x1}px ${y2}px, ${x1}px ${y1}px)`;
}
var EMPTY_SHEET = createWorksheet("Sheet1", 1);
function sameIndices(previous, next) {
  let last = next.length - 1;
  return previous.length === next.length && previous[0] === next[0] && previous[last] === next[last];
}
var GridView = class {
  ctx;
  doc;
  root;
  scroller;
  space;
  view;
  corner;
  quads = {};
  colHeaders;
  rowHeaders;
  measurer;
  overlay = {};
  hooks = /* @__PURE__ */ new Set();
  metrics;
  geometry;
  /** The rows and columns the last paint showed, per pane. */
  visible = { rows: [], cols: [], frozenRows: [], frozenCols: [] };
  extentRow = 0;
  extentCol = 0;
  #cache = new CellViewCache({
    workbook: () => this.workbook(),
    sheet: () => this.sheet(),
    sheetIndex: () => this.sheetIndex(),
    session: () => this.ctx.session()
  });
  #cancelFrame;
  #zoomOverride = /* @__PURE__ */ new Map();
  /** The horizontal and vertical lines: freeze lines, or the draggable split bars. */
  barH;
  barV;
  /** Bar positions (pixels) while a split bar is being dragged. */
  splitDrag;
  #paintedMode;
  #splitScroll = /* @__PURE__ */ new WeakMap();
  #sheetRef;
  #errorCells;
  #errorWindow;
  #dataVersion = 0;
  #paintedCells;
  #offAudit;
  #splitWheelBound = false;
  #wheelHandler = (event) => this.#onWheel(event);
  constructor(ctx, container) {
    this.ctx = ctx, this.doc = container.ownerDocument;
    let doc = this.doc;
    this.measurer = createTextMeasurer(doc), this.root = h(doc, "div", "xg-root", { part: "grid" }), this.scroller = h(doc, "div", "xg-scroller"), this.space = h(doc, "div", "xg-space"), this.view = h(doc, "div", "xg-view"), this.space.append(this.view), this.scroller.append(this.space), this.root.append(this.scroller);
    for (let q of QUADRANTS) {
      let box = h(doc, "div", `xg-q xg-q-${q}`), plane = h(doc, "div", "xg-plane"), cells = new CellLayer(doc), lines = new GridlineLayer(doc), overlay = new SelectionLayer(doc), drawings = h(doc, "div", "xg-drawings");
      for (let painted of [lines.element, cells.element, overlay.element])
        painted.setAttribute("aria-hidden", "true");
      plane.append(lines.element, cells.element, overlay.element, drawings), box.append(plane), this.view.append(box), this.quads[q] = { box, plane, cells, lines, overlay, drawings };
    }
    let pane = (axis) => {
      let box = h(doc, "div", `xg-hbox xg-hbox-${axis}`, { "aria-hidden": "true" }), layer = new HeaderLayer(doc, axis);
      return box.append(layer.element), this.view.append(box), { box, layer };
    };
    this.colHeaders = { frozen: pane("col"), scroll: pane("col") }, this.rowHeaders = { frozen: pane("row"), scroll: pane("row") }, this.corner = h(doc, "div", "xg-corner", { role: "button", title: ctx.t("Select All") }), this.barH = h(doc, "div", "xg-freeze-h"), this.barV = h(doc, "div", "xg-freeze-v"), this.view.append(this.corner, this.barH, this.barV), container.append(this.root), this.scroller.addEventListener(
      "scroll",
      () => {
        this.#syncSplitView(), this.schedule();
      },
      { passive: true }
    ), this.#offAudit = onAuditChange(ctx, () => {
      this.#errorCells = void 0, this.#errorWindow = void 0, this.#dataVersion++, this.schedule();
    }), this.rebuild();
  }
  workbook() {
    return this.ctx.workbook();
  }
  sheetIndex() {
    return this.ctx.activeSheet();
  }
  sheet() {
    return this.workbook()?.sheets[this.sheetIndex()];
  }
  zoom() {
    let sheet = this.sheet();
    return (sheet && this.#zoomOverride.get(sheet)) ?? sheet?.view?.zoom ?? 100;
  }
  /** Sets the zoom of the view shown (Normal, Page Layout or Page Break Preview), saved with the sheet (no undo step, as in Excel). */
  setZoom(percent) {
    let sheet = this.sheet();
    if (!sheet) return;
    let value = Math.max(10, Math.min(400, Math.round(percent))), session = this.ctx.session();
    if (session) {
      this.#zoomOverride.delete(sheet), session.setViewState(this.sheetIndex(), { zoom: value });
      return;
    }
    this.#zoomOverride.set(sheet, value), this.rebuild();
  }
  /** Recreates metrics (structure, sizes, zoom or sheet changed) and repaints. */
  rebuild() {
    let sheet = this.sheet(), same = sheet === this.#sheetRef;
    if (!same) {
      this.#sheetRef = sheet;
      for (let q of QUADRANTS) this.quads[q].cells.clear();
    }
    this.metrics = createGridMetrics(sheet ?? EMPTY_SHEET, { zoom: this.zoom() }), this.extentRow = same ? Math.max(this.metrics.lastRow, this.extentRow) : this.metrics.lastRow, this.extentCol = same ? Math.max(this.metrics.lastCol, this.extentCol) : this.metrics.lastCol, this.clearViews(), this.#layout(), this.paint();
  }
  /** Drops cached cell views (after any model change) and schedules a repaint. */
  invalidate() {
    this.clearViews(), this.schedule();
  }
  clearViews() {
    this.#cache.clear(), this.#errorCells = void 0, this.#errorWindow = void 0, this.#dataVersion++;
  }
  /** Visible cells on the active sheet flagged by enabled background Error Checking rules. */
  #backgroundErrors(vis) {
    if (this.#errorCells && this.#errorWindow === vis) return this.#errorCells;
    let cells = /* @__PURE__ */ new Set(), wb = this.workbook();
    if (wb) {
      let rules = auditState(this.ctx).rules;
      if (rules.length > 0) {
        let sheetIndex = this.sheetIndex(), panes4 = [
          [vis.rows, vis.cols],
          [vis.frozenRows, vis.cols],
          [vis.rows, vis.frozenCols],
          [vis.frozenRows, vis.frozenCols]
        ];
        for (let [rows, cols] of panes4) {
          if (!rows.length || !cols.length) continue;
          let range2 = {
            start: { row: rows[0], col: cols[0] },
            end: { row: rows[rows.length - 1], col: cols[cols.length - 1] }
          };
          for (let issue of findErrorsInRange(wb, sheetIndex, range2, rules))
            cells.add(`${issue.row}:${issue.col}`);
        }
      }
    }
    return this.#errorCells = cells, this.#errorWindow = vis, cells;
  }
  /** Grows the scroll extent so `row`/`col` (and some margin) are reachable. */
  ensureExtent(row2, col) {
    let r = Math.max(this.extentRow, row2 + 30), c = Math.max(this.extentCol, col + 10);
    r === this.extentRow && c === this.extentCol || (this.extentRow = Math.min(r, 1048575), this.extentCol = Math.min(c, 16383), this.#layout());
  }
  headerSizes() {
    if (this.sheet()?.view.showHeaders === false) return { w: 0, h: 0 };
    let zoom = this.metrics.zoom;
    return { w: rowHeaderWidth(this.extentRow, zoom), h: columnHeaderHeight(zoom) };
  }
  #layout() {
    let { w, h: hh } = this.headerSizes();
    this.space.style.width = `${w + this.metrics.totalWidth(this.extentCol)}px`, this.space.style.height = `${hh + this.metrics.totalHeight(this.extentRow)}px`;
  }
  #geometry() {
    let { w, h: hh } = this.headerSizes(), width = this.scroller.clientWidth || this.root.clientWidth || 800, height = this.scroller.clientHeight || this.root.clientHeight || 600;
    return new GridGeometry({
      metrics: this.metrics,
      freeze: this.sheet()?.view.freeze,
      headerW: w,
      headerH: hh,
      width,
      height,
      scrollLeft: this.scroller.scrollLeft,
      scrollTop: this.scroller.scrollTop,
      split: this.splitState()
    });
  }
  /** The split window in pixels with the scroll of its left and top panes, or undefined. */
  splitState() {
    let sheet = this.sheet(), split2 = sheet?.view.split;
    if (!sheet || !split2 || split2.x <= 0 && split2.y <= 0) {
      sheet && this.#splitScroll.delete(sheet);
      return;
    }
    let zoom = this.metrics.zoom, x = this.splitDrag?.x ?? splitToPx(split2.x, zoom), y = this.splitDrag?.y ?? splitToPx(split2.y, zoom), scroll = this.#splitScroll.get(sheet);
    return scroll || (scroll = {
      left: split2.topLeft ? this.metrics.colLeft(split2.topLeft.col) : 0,
      top: split2.topLeft ? this.metrics.rowTop(split2.topLeft.row) : 0
    }, this.#splitScroll.set(sheet, scroll)), { x, y, left: scroll.left, top: scroll.top };
  }
  /** The split View > Split makes with `active` selected, from the painted window. */
  splitAt(active2) {
    let g = this.#geometry(), split2 = splitAtCell(
      this.metrics,
      active2,
      { left: g.mainOx, top: g.mainOy },
      { width: g.cellsW, height: g.cellsH }
    );
    if (!split2) return;
    let topLeft = { row: this.metrics.rowAt(g.mainOy), col: this.metrics.colAt(g.mainOx) };
    return { split: split2, topLeft };
  }
  /**
   * Writes the panes' scroll positions into the sheet view, as Excel saves them: the scrolling
   * pane's first cell is `pane/@topLeftCell` (`view.topLeft`), the top-left pane's `split.topLeft`.
   */
  #syncSplitView() {
    let view = this.sheet()?.view, state = this.splitState();
    if (!view?.split || !state || this.splitDrag) return;
    let m = this.metrics, g = this.#geometry(), main = { row: m.rowAt(g.scrollTop), col: m.colAt(g.scrollLeft) }, first = {
      row: m.rowAt(state.y > 0 ? state.top : g.scrollTop),
      col: m.colAt(state.x > 0 ? state.left : g.scrollLeft)
    }, differs = (a, b) => !a || a.row !== b.row || a.col !== b.col;
    differs(view.topLeft, main) && (view.topLeft = main), differs(view.split.topLeft, first) && (view.split.topLeft = first);
  }
  /** Shows `cell` at the top-left of the scrolling pane (a loaded sheet's saved scroll position). */
  showTopLeft(cell) {
    if (!this.sheet()?.view.split) return this.reveal(cell.row, cell.col);
    this.ensureExtent(cell.row, cell.col), this.scroller.scrollLeft = this.metrics.colLeft(cell.col), this.scroller.scrollTop = this.metrics.rowTop(cell.row), this.schedule();
  }
  /** Wheel over the top or left panes of a split scrolls that pane, not the native scroller. */
  #onWheel(event) {
    let sheet = this.sheet(), split2 = this.splitState(), scroll = sheet && this.#splitScroll.get(sheet);
    if (!split2 || !scroll || event.ctrlKey) return;
    let { x, y } = this.clientToView(event.clientX, event.clientY), g = this.geometry, inLeft = split2.x > 0 && x >= g.headerW && x < g.headerW + split2.x, inTop = split2.y > 0 && y >= g.headerH && y < g.headerH + split2.y;
    if (!inLeft && !inTop) return;
    let swap = event.shiftKey && !event.deltaX, dx = swap ? event.deltaY : event.deltaX, dy = swap ? 0 : event.deltaY;
    event.deltaMode === 1 && (dx *= 40, dy *= 40), inLeft ? scroll.left = Math.max(0, scroll.left + dx) : this.scroller.scrollLeft += dx, inTop ? scroll.top = Math.max(0, scroll.top + dy) : this.scroller.scrollTop += dy, event.preventDefault(), this.#syncSplitView(), this.schedule();
  }
  schedule() {
    this.#cancelFrame || (this.#cancelFrame = nextFrame(this.root, () => {
      this.#cancelFrame = void 0, this.paint();
    }));
  }
  /** The cached core view of a cell; null when it paints nothing. */
  cellViewAt(row2, col) {
    return this.#cache.get(row2, col);
  }
  /** The active cell's range, merge-expanded. */
  activeRange() {
    let active2 = this.ctx.selection.get().active, sheet = this.sheet();
    return (sheet && mergeAt(sheet, active2.row, active2.col)) ?? cellRange(active2);
  }
  clientToView(clientX, clientY) {
    let rect = this.view.getBoundingClientRect();
    return { x: clientX - rect.left, y: clientY - rect.top };
  }
  hitClient(clientX, clientY) {
    let { x, y } = this.clientToView(clientX, clientY);
    return this.geometry.hit(x, y);
  }
  /** Scrolls so a cell is fully visible in the scrolling pane. */
  reveal(row2, col) {
    this.ensureExtent(row2, col), this.geometry = this.#geometry();
    let next = scrollToReveal(this.geometry, row2, col);
    next.left !== this.scroller.scrollLeft && (this.scroller.scrollLeft = next.left), next.top !== this.scroller.scrollTop && (this.scroller.scrollTop = next.top), this.schedule();
  }
  paint() {
    this.#cancelFrame?.(), this.#cancelFrame = void 0;
    let g = this.#geometry(), sheet = this.sheet(), before = this.#paintedMode;
    before && before.sheet === sheet && before.kind !== g.mode && g.mode !== "none" && (before.kind === "freeze" && g.mode === "split" ? (this.scroller.scrollLeft = before.ox, this.scroller.scrollTop = before.oy) : before.kind === "split" && g.mode === "freeze" && (this.scroller.scrollLeft = Math.max(0, before.ox - g.frozenW), this.scroller.scrollTop = Math.max(0, before.oy - g.frozenH)), g = this.#geometry()), this.geometry = g;
    let needSplitWheel = g.mode === "split";
    needSplitWheel !== this.#splitWheelBound && (this.#splitWheelBound = needSplitWheel, needSplitWheel ? this.view.addEventListener("wheel", this.#wheelHandler, { passive: false }) : this.view.removeEventListener("wheel", this.#wheelHandler)), this.#paintedMode = { sheet, kind: g.mode, ox: g.mainOx, oy: g.mainOy }, g.scrollTop + g.height > this.metrics.totalHeight(this.extentRow) - 400 && this.ensureExtent(this.extentRow + 200, 0), g.scrollLeft + g.width > this.metrics.totalWidth(this.extentCol) - 300 && this.ensureExtent(0, this.extentCol + 10);
    let freeze2 = sheet?.view.freeze, viewport = {
      scrollLeft: g.scrollLeft,
      scrollTop: g.scrollTop,
      width: g.cellsW + 40,
      height: g.cellsH + 30
    }, window2 = g.split ? splitVisible(this.metrics, {
      ...g.split,
      mainLeft: g.scrollLeft,
      mainTop: g.scrollTop,
      width: viewport.width,
      height: viewport.height
    }) : visibleCells(this.metrics, viewport, freeze2), prev = this.#paintedCells, previousGeometry = prev?.geometry, sameWindow = !(previousGeometry?.metrics !== this.metrics || prev?.sheet !== sheet) && sameIndices(this.visible.rows, window2.rows) && sameIndices(this.visible.cols, window2.cols) && sameIndices(this.visible.frozenRows, window2.frozenRows) && sameIndices(this.visible.frozenCols, window2.frozenCols);
    sameWindow || (this.visible = window2);
    let vis = this.visible, layoutChanged = !previousGeometry || previousGeometry.width !== g.width || previousGeometry.height !== g.height || previousGeometry.headerW !== g.headerW || previousGeometry.headerH !== g.headerH || previousGeometry.frozenW !== g.frozenW || previousGeometry.frozenH !== g.frozenH || previousGeometry.fRows !== g.fRows || previousGeometry.fCols !== g.fCols || previousGeometry.mode !== g.mode;
    layoutChanged && (this.view.style.width = `${g.width}px`, this.view.style.height = `${g.height}px`);
    let zoom = this.metrics.zoom, selection = this.ctx.selection.get(), overlay = { ...this.overlay, showHandle: !this.ctx.readOnly() }, gridlines = sheet?.view.showGridLines !== false, workbook = this.workbook(), image = sheet?.backgroundPicture, background = workbook && image ? workbookImageUrl(workbook, image) : void 0, backgroundChanged = prev?.background !== background;
    backgroundChanged && (this.view.toggleAttribute("data-sheet-background", background !== void 0), background ? this.view.style.setProperty("--xg-background", `url("${background}")`) : this.view.style.removeProperty("--xg-background"));
    let maxRow = Math.max(vis.rows[vis.rows.length - 1] ?? 0, vis.frozenRows[vis.frozenRows.length - 1] ?? 0) + 1, maxCol = Math.max(vis.cols[vis.cols.length - 1] ?? 0, vis.frozenCols[vis.frozenCols.length - 1] ?? 0) + 1, dataChanged = prev?.dataVersion !== this.#dataVersion, repaint = dataChanged || !sameWindow || layoutChanged || prev?.gridlines !== gridlines, numericColumns = this.ctx.workbook()?.refMode === "R1C1", headersChanged = !sameWindow || layoutChanged || prev?.selection !== selection || prev?.numericColumns !== numericColumns, overlayChanged = headersChanged || dataChanged || prev?.overlay.copyRange !== overlay.copyRange || prev?.overlay.references !== overlay.references || prev?.overlay.fillPreview !== overlay.fillPreview || prev?.overlay.showHandle !== overlay.showHandle;
    this.#paintedCells = {
      dataVersion: this.#dataVersion,
      sheet,
      gridlines,
      background,
      geometry: g,
      selection,
      numericColumns,
      overlay
    };
    let activeRange = overlayChanged ? this.activeRange() : void 0, errorCells = repaint && sheet ? this.#backgroundErrors(vis) : void 0;
    for (let q of QUADRANTS) {
      let nodes = this.quads[q];
      if (layoutChanged) {
        let box = g.box(q);
        nodes.box.hidden = box.w <= 0 || box.h <= 0, nodes.box.hidden || place(nodes.box, box.x, box.y, box.w, box.h);
      }
      if (nodes.box.hidden) continue;
      let { ox, oy } = g.origin(q), prior = previousGeometry?.origin(q);
      if ((layoutChanged || backgroundChanged || prior?.ox !== ox || prior.oy !== oy) && (nodes.box.style.backgroundPosition = background ? `${-ox}px ${-oy}px` : "", nodes.plane.style.transform = `translate3d(${-ox}px, ${-oy}px, 0)`), repaint) {
        let rows = q === "top" || q === "corner" ? vis.frozenRows : vis.rows, cols = q === "left" || q === "corner" ? vis.frozenCols : vis.cols;
        nodes.lines.render(this.metrics, rows, cols, gridlines), sheet && nodes.cells.render(
          buildItems({
            sheet,
            metrics: this.metrics,
            zoom,
            rows,
            cols,
            view: (r, c) => this.cellViewAt(r, c),
            measure: (text3, font) => this.measurer.measure(text3, font),
            hasFormula: (r, c) => getCell(sheet, r, c)?.formula !== void 0,
            hasErrorMark: (r, c) => errorCells?.has(`${r}:${c}`) ?? false,
            fitNumber: (r, c, width, font) => fitNumber(
              this.workbook(),
              sheet,
              r,
              c,
              width,
              (text3) => this.measurer.measure(text3, font)
            )
          }),
          zoom
        );
      }
      overlayChanged && nodes.overlay.render(this.metrics, {
        ...overlay,
        selection: selection.sheet === this.sheetIndex() ? selection : void 0,
        activeRange,
        maxRow,
        maxCol
      });
    }
    paintChrome(
      {
        colHeaders: this.colHeaders,
        rowHeaders: this.rowHeaders,
        corner: this.corner,
        freezeH: this.barH,
        freezeV: this.barV
      },
      g,
      this.metrics,
      vis,
      selection,
      layoutChanged,
      headersChanged,
      numericColumns
    );
    for (let hook of this.hooks) hook(this);
  }
  destroy() {
    this.#cancelFrame?.(), this.#offAudit?.(), this.#offAudit = void 0, this.#splitWheelBound && (this.#splitWheelBound = false, this.view.removeEventListener("wheel", this.#wheelHandler)), this.root.remove();
    for (let q of QUADRANTS) this.quads[q].cells.clear();
    this.hooks.clear();
  }
};
var HOVER_MS = 350;
function wireTooltips(view) {
  let tip = h(view.doc, "div", "xg-popup xg-tip", { role: "tooltip" });
  tip.hidden = true, view.view.append(tip);
  let timer, shownFor = "", hide = () => {
    timer && clearTimeout(timer), timer = void 0, tip.hidden = true, shownFor = "";
  }, show = (at) => {
    let sheet = view.sheet();
    if (!sheet) return;
    let comment = sheet.comments.find(
      (c) => c.address.row === at.row && c.address.col === at.col
    ), link = sheet.hyperlinks.find((l) => rangeContains(l.range, at));
    if (!comment && !link) return hide();
    if (tip.replaceChildren(), comment) {
      if (view.view.querySelector(`[data-note="${at.row}:${at.col}"]`)) return hide();
      renderAnnotation(tip, comment);
    } else if (link) {
      let target52 = link.target ?? link.location ?? "";
      tip.textContent = `${link.tooltip ?? target52}
${view.ctx.t("Ctrl+click to follow the link.")}`;
    }
    tip.hidden = false;
    let g = view.geometry;
    placeAnnotationPopup(tip, g.rangeBox({ start: at, end: at }), g.width, g.height);
  }, onMove = (event) => {
    if (event.buttons) return hide();
    let hit = view.hitClient(event.clientX, event.clientY);
    if (hit.area !== "cell") return hide();
    let key = `${hit.row}:${hit.col}`;
    if (key === shownFor) return;
    hide();
    let sheet = view.sheet();
    (sheet?.comments.some((c) => c.address.row === hit.row && c.address.col === hit.col) || sheet?.hyperlinks.some((l) => rangeContains(l.range, hit))) && (shownFor = key, timer = setTimeout(() => show({ row: hit.row, col: hit.col }), HOVER_MS));
  };
  return view.view.addEventListener("pointermove", onMove), view.view.addEventListener("pointerleave", hide), view.view.addEventListener("pointerdown", hide), view.scroller.addEventListener("scroll", hide, { passive: true }), () => {
    hide(), view.view.removeEventListener("pointermove", onMove), view.view.removeEventListener("pointerleave", hide), view.view.removeEventListener("pointerdown", hide), view.scroller.removeEventListener("scroll", hide), tip.remove();
  };
}
function workbookLocation(target52) {
  let value = target52.trim();
  return value.startsWith("#") ? value.slice(1) : /^[a-z][a-z0-9+.-]+:/i.test(value) || /[\\/]/.test(value) ? void 0 : value;
}
function followLink(view, selection, row2, col) {
  let sheet = view.sheet(), workbook = view.workbook(), link = sheet?.hyperlinks.find((l) => rangeContains(l.range, { row: row2, col }));
  if (!link || !workbook) return false;
  let inside = link.target ? workbookLocation(link.target) : void 0;
  if (link.target && !(inside && goTo(view, selection, inside))) {
    let policy = hyperlinkPolicy(link.target);
    return policy.open ? viewOf(view.root)?.open(link.target, "_blank", "noopener,noreferrer") : view.ctx.toast(
      view.ctx.t(
        policy.store ? "This link is kept in the workbook, but only web and e-mail links open from the editor." : "This link was not opened because its address is not allowed."
      ),
      "warning"
    ), true;
  }
  return link.target || goTo(view, selection, link.location ?? ""), true;
}
function goTo(view, selection, location) {
  let workbook = view.workbook();
  if (!workbook) return false;
  let text3 = location.replace(/^#/, ""), name = workbook.definedNames.find((n) => n.name.toLowerCase() === text3.toLowerCase()), target52 = referenceTarget(name ? name.formula : text3);
  if (!target52) return false;
  let sheetIndex = target52.sheet ? workbook.sheets.indexOf(sheetByName(workbook, target52.sheet)) : view.sheetIndex();
  if (sheetIndex < 0) return false;
  sheetIndex !== view.sheetIndex() && view.ctx.setActiveSheet(sheetIndex);
  let next = selectCell(sheetIndex, workbook.sheets[sheetIndex], target52.range.start);
  return selection.set({ ...next, ranges: [target52.range] }, target52.range.start), true;
}

// src/touch-targets.ts
var TOUCH_CONTROL_MEDIA = "(pointer: coarse), (max-width: 767px)";

// src/xlsx/grid/styles.ts
var GRID_CSS = `
.xg-root [hidden]{display:none!important}
.xg-root{position:relative;overflow:hidden;width:100%;height:100%;min-height:0;outline:none;
	background:var(--xve-sheet-bg, var(--office-paper, #fff));color:#000;font-family:var(--xve-font, var(--office-font, system-ui, sans-serif));
	-webkit-user-select:none;user-select:none;contain:strict}
.xg-scroller{position:absolute;inset:0;overflow:auto;overscroll-behavior:contain;touch-action:pan-x pan-y}
.xg-space{position:relative}
.xg-view{position:sticky;left:0;top:0;overflow:hidden;cursor:cell;touch-action:pan-x pan-y}
.xg-q,.xg-hbox{position:absolute;overflow:hidden}
.xg-q{background-image:var(--xg-background, none)}
.xg-plane{position:absolute;left:0;top:0;will-change:transform}
.xg-cells,.xg-lines,.xg-overlay,.xg-drawings{position:absolute;left:0;top:0}
.xg-gl{position:absolute;background:var(--xve-grid-line, var(--office-canvas-gridline, #e1e1e1))}
.xg-c{position:absolute;box-sizing:border-box;overflow:visible}
.xg-c[hidden],.xg-gl[hidden],.xg-hd[hidden]{display:none}
.xg-c-over{z-index:1}
.xg-t{position:absolute;top:0;bottom:0;display:flex;box-sizing:border-box;overflow:hidden;line-height:1.15}
.xg-t.xg-wrap{white-space:pre-wrap;overflow-wrap:anywhere}
.xg-t.xg-wrap>.xg-tx{display:block;width:100%}
.xg-t.xg-vert{writing-mode:vertical-rl;text-orientation:upright}
.xg-t.xg-over{background:var(--xve-sheet-bg, var(--office-paper, #fff))}
.xg-view[data-sheet-background] .xg-t.xg-over{background:transparent}
.xg-c[style*="background-color"]>.xg-t.xg-over,.xg-c-fill>.xg-t.xg-over{background:transparent}
.xg-tx{display:inline-block;white-space:inherit}
.xg-link{cursor:pointer}
.xg-b{position:absolute;left:-1px;top:-1px;box-sizing:border-box;pointer-events:none}
.xg-diag{position:absolute;left:0;top:0;pointer-events:none}
.xg-spark{position:absolute;left:0;top:0;pointer-events:none;overflow:hidden}
.xg-db{position:absolute;left:2px;top:2px;bottom:2px;border:1px solid;box-sizing:border-box}
.xg-ic,.xg-data-badge{position:absolute;left:2px;top:50%;transform:translateY(-50%)}
.xg-data-badge{fill:none;stroke:currentColor;stroke-width:1.5;stroke-linecap:round;stroke-linejoin:round}
.xg-cm{position:absolute;right:0;top:0;width:0;height:0;border-left:6px solid transparent;border-top:6px solid #d13438;z-index:2}
.xg-er{position:absolute;left:0;top:0;width:0;height:0;border-right:6px solid transparent;border-top:6px solid #107c41;z-index:2}
.xg-overlay{pointer-events:none;z-index:3}
.xg-shade{position:absolute;background:var(--xve-selection, color-mix(in srgb, var(--office-accent, #217346) 12%, transparent))}
.xg-outline{position:absolute;box-sizing:border-box;border:2px solid var(--xve-selection-border, var(--office-accent, #217346))}
.xg-active{position:absolute;box-sizing:border-box;border:1px solid var(--xve-selection-border, var(--office-accent, #217346))}
.xg-handle{position:absolute;box-sizing:border-box;background:var(--xve-selection-border, var(--office-accent, #217346));border:1px solid #fff;pointer-events:auto;cursor:crosshair}
.xg-ants{position:absolute;box-sizing:border-box;--a:var(--xve-selection-border, var(--office-accent, #217346));
	background-image:linear-gradient(90deg,var(--a) 50%,transparent 50%),linear-gradient(90deg,var(--a) 50%,transparent 50%),linear-gradient(0deg,var(--a) 50%,transparent 50%),linear-gradient(0deg,var(--a) 50%,transparent 50%);
	background-repeat:repeat-x,repeat-x,repeat-y,repeat-y;background-size:8px 2px,8px 2px,2px 8px,2px 8px;
	background-position:0 0,0 100%,0 0,100% 0;animation:xg-ants .5s linear infinite}
@keyframes xg-ants{to{background-position:8px 0,-8px 100%,0 -8px,100% 8px}}
@media (prefers-reduced-motion:reduce){.xg-ants{animation:none}}
.xg-fill-preview{position:absolute;box-sizing:border-box;border:1px dashed #666}
.xg-refbox{position:absolute;box-sizing:border-box;border:2px solid}
.xg-remote-layer{position:absolute;left:0;top:0;pointer-events:none;z-index:3}
.xg-remote{position:absolute;box-sizing:border-box;border:2px solid}
.xg-remote[hidden]{display:none}
.xg-remote-tag{position:absolute;left:-2px;bottom:100%;max-width:160px;padding:0 4px;height:16px;line-height:16px;
	font:600 11px/16px var(--xve-font, var(--office-font, system-ui,sans-serif));color:#fff;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;border-radius:2px 2px 2px 0}
.xg-remote[data-tag="inside"] .xg-remote-tag{bottom:auto;top:0;left:0;border-radius:0 0 2px 0}
.xg-remote-tag{transition:opacity .2s ease}
.xg-remote[data-settled] .xg-remote-tag{opacity:0}
.xg-hbox{background:var(--xve-header-bg, var(--office-surface, #f3f3f3));z-index:4;color-scheme:var(--office-color-scheme, light)}
.xg-hdr-plane{position:absolute;left:0;top:0;will-change:transform}
.xg-hd{position:absolute;box-sizing:border-box;display:flex;align-items:center;justify-content:center;
	color:var(--xve-header-fg, var(--office-foreground, #444));border-right:1px solid var(--xve-header-line, var(--office-border, #d4d4d4));border-bottom:1px solid var(--xve-header-line, var(--office-border, #d4d4d4));overflow:hidden;white-space:nowrap}
.xg-hdr-col .xg-hd{top:0;height:100%}
.xg-hdr-row .xg-hd{left:0;width:100%}
.xg-hd-sel{background:var(--xve-header-active-bg, var(--office-selected, #e1e1e1));color:var(--xve-selection-border, var(--office-accent-ink, var(--office-accent, #217346)));font-weight:600}
.xg-hdr-col .xg-hd-sel{box-shadow:inset 0 -2px 0 var(--xve-selection-border, var(--office-accent, #217346))}
.xg-hdr-row .xg-hd-sel{box-shadow:inset -2px 0 0 var(--xve-selection-border, var(--office-accent, #217346))}
.xg-hd-full{background:var(--xve-header-full-bg, var(--office-selected, #cde6d7));color:var(--xve-selection-border, var(--office-accent-ink, var(--office-accent, #185c37)));font-weight:600}
.xg-hdr-col{cursor:s-resize}.xg-hdr-row{cursor:e-resize}
.xg-hdr-col .xg-hd,.xg-hdr-row .xg-hd{cursor:inherit}
.xg-corner{position:absolute;left:0;top:0;background:var(--xve-header-bg, var(--office-surface, #f3f3f3));z-index:5;box-sizing:border-box;
	border-right:1px solid var(--xve-header-line, var(--office-border, #d4d4d4));border-bottom:1px solid var(--xve-header-line, var(--office-border, #d4d4d4));cursor:default}
.xg-corner::after{content:"";position:absolute;right:3px;bottom:3px;border-left:9px solid transparent;border-bottom:9px solid #b4b4b4}
.xg-freeze-h,.xg-freeze-v{position:absolute;background:var(--xve-freeze-line, #9b9b9b);z-index:6;pointer-events:none}
.xg-freeze-h.xg-split-bar,.xg-freeze-v.xg-split-bar{pointer-events:auto;background:var(--xve-split-bar, var(--office-border, #b4b4b4));touch-action:none}
.xg-freeze-h.xg-split-bar{cursor:row-resize}.xg-freeze-v.xg-split-bar{cursor:col-resize}
.xg-col-resize{cursor:col-resize!important}.xg-row-resize{cursor:row-resize!important}
.xg-resize-guide{position:absolute;z-index:8;border:0 dashed #666;pointer-events:none}
.xg-editor-host{position:absolute;z-index:7;box-sizing:border-box;opacity:0;overflow:hidden;pointer-events:none;background:#fff;color:#000;line-height:1.25}
.xg-editor-host.xg-editing{opacity:1;pointer-events:auto;overflow:visible;cursor:text;
	box-shadow:0 0 0 2px var(--xve-selection-border, var(--office-accent, #217346)),0 2px 6px rgba(0,0,0,.25)}
.xg-editor-host .xg-field-backdrop,.xg-editor-host .xg-field-input{padding:1px 3px}
.xg-sink{position:absolute;left:0;top:0;width:1px;height:1px;opacity:0;padding:0;border:0;resize:none;overflow:hidden;pointer-events:none}
.xg-field{position:relative}
.xg-field-backdrop,.xg-field-input{margin:0;border:0;box-sizing:border-box;font:inherit;line-height:inherit;letter-spacing:inherit;
	padding:inherit;white-space:pre-wrap;overflow-wrap:anywhere;word-break:normal;tab-size:4}
.xg-field-backdrop{position:absolute;inset:0;overflow:hidden;color:inherit;pointer-events:none;visibility:hidden}
.xg-field.xg-formula .xg-field-backdrop{visibility:visible}
.xg-field-input{position:relative;display:block;width:100%;height:100%;resize:none;outline:none;background:transparent;color:inherit;overflow:hidden}
.xg-field.xg-formula .xg-field-input{color:transparent;caret-color:#000}
.xg-ref{font:inherit}
.xg-editor-host .xg-field{width:100%;height:100%}
.xg-dd{position:absolute;z-index:6;width:17px;height:17px;box-sizing:border-box;border:1px solid #c8c8c8;background:#f3f3f3;
	display:flex;align-items:center;justify-content:center;cursor:default;pointer-events:auto}
.xg-dd::before{content:"";border-left:4px solid transparent;border-right:4px solid transparent;border-top:5px solid #444}
.xg-fb{position:absolute;z-index:6;box-sizing:border-box;padding:0;border:1px solid #c8c8c8;background:#f3f3f3;display:flex;align-items:center;justify-content:center;cursor:default;pointer-events:auto}
.xg-fb::before{content:"";border-left:4px solid transparent;border-right:4px solid transparent;border-top:5px solid #444}
.xg-fb-active{background:#dcebe1;border-color:var(--xve-selection-border, var(--office-accent, #217346))}
.xg-fb-active::before{border:0;width:8px;height:8px;background:var(--xve-selection-border, var(--office-accent, #217346));clip-path:polygon(0 0,100% 0,62% 50%,62% 100%,38% 85%,38% 50%)}
.xg-fmenu{padding:4px 0;font-size:13px;max-height:calc(100% - 8px)}
.xg-fmenu:popover-open{max-height:calc(100vh - 8px)}
.xg-fm-row{position:relative}
.xg-fm-sep{border-top:1px solid var(--xve-border, var(--office-border, #d8d8d8));margin-top:3px;padding-top:3px}
.xg-fm-item{display:block;width:100%;text-align:left;padding:4px 14px;border:0;background:transparent;color:inherit;font:inherit;cursor:default}
.xg-fm-item:hover:not(:disabled),.xg-fm-item:focus-visible{background:var(--xve-accent, var(--office-selected, #e1efe6));outline:none}
.xg-fm-item:disabled{opacity:.45}
.xg-fm-parent::after{content:"";position:absolute;right:10px;top:50%;margin-top:-4px;border-top:4px solid transparent;border-bottom:4px solid transparent;border-left:5px solid currentColor}
.xg-fm-sub{position:absolute;left:100%;top:-4px;min-width:200px;padding:4px 0;max-height:360px;overflow:auto}
.xg-fm-sub[hidden]{display:none}
.xg-fm-head{padding:4px 14px;font-weight:600}
.xg-fm-swatches{display:flex;flex-wrap:wrap;gap:3px;padding:2px 14px 6px;max-width:220px}
.xg-fm-swatch{width:18px;height:18px;border:1px solid #888;padding:0}
.xg-fm-values{padding:4px 10px 6px;border-top:1px solid var(--xve-border, var(--office-border, #d8d8d8));margin-top:3px}
.xg-fm-search{box-sizing:border-box;width:100%;margin:4px 0;padding:3px 6px;font:inherit;border:1px solid var(--xve-border, var(--office-border, #c8c8c8));background:transparent;color:inherit}
.xg-fm-list{list-style:none;margin:2px 0;padding:0 0 0 4px;max-height:180px;overflow:auto;border:1px solid var(--xve-border, var(--office-border, #d8d8d8))}
.xg-fm-check{display:flex;align-items:center;gap:6px;padding:2px 4px;white-space:nowrap}
.xg-fm-empty{padding:4px;opacity:.7}
.xg-fm-buttons{display:flex;gap:6px;justify-content:flex-end;margin-top:6px}
.xg-fm-buttons button{min-width:64px;padding:3px 10px;border:1px solid var(--xve-border, var(--office-border, #c8c8c8));border-radius:3px;background:var(--xve-secondary, var(--office-surface, #f3f3f3));color:inherit;font:inherit}
.xg-fm-buttons .xg-fm-ok{background:var(--xve-selection-border, var(--office-accent, #217346));color:#fff;border-color:transparent}
.xg-popup:popover-open{position:fixed;inset:auto;margin:0;overflow:visible}
.xg-popup{position:absolute;z-index:20;background:var(--xve-popover, var(--office-popover, #fff));color:var(--xve-popover-foreground, var(--office-popover-foreground, #222));
	border:1px solid var(--xve-border, var(--office-border, #c8c8c8));box-shadow:0 4px 12px rgba(0,0,0,.18);font-size:13px;border-radius:4px}
.xg-list{max-height:220px;overflow:auto;min-width:120px;padding:2px 0;margin:0;list-style:none}
.xg-list [role=option]{padding:3px 10px;cursor:default;white-space:nowrap}
.xg-list [aria-selected=true]{background:var(--xve-accent, var(--office-selected, #e1efe6))}
.xg-tip{padding:6px 8px;max-width:260px;white-space:pre-wrap;background:#fffbe6;color:#222;pointer-events:none}
.xg-tip b{display:block;margin-bottom:2px}
.xg-alert{padding:12px 14px;max-width:340px}
.xg-alert h3{margin:0 0 6px;font-size:14px}
.xg-alert p{margin:0 0 10px;white-space:pre-wrap}
.xg-alert .xg-actions{display:flex;gap:6px;justify-content:flex-end}
.xg-alert button{min-width:64px;padding:4px 10px;border:1px solid var(--xve-border, var(--office-border, #c8c8c8));border-radius:3px;background:var(--xve-secondary, var(--office-surface, #f3f3f3));color:inherit;font:inherit}
.xg-alert button:first-child{background:var(--xve-selection-border, var(--office-accent, #217346));color:#fff;border-color:transparent}
.xg-drawings{z-index:4}
.xg-obj{position:absolute;box-sizing:border-box;pointer-events:auto;cursor:default;touch-action:none}
.xg-obj img,.xg-obj svg{display:block;width:100%;height:100%;pointer-events:none}
.xg-chart svg [data-chart-series],.xg-chart svg [data-chart-part]{pointer-events:auto}
.xg-obj.xg-chart{background:#fff;outline:1px solid #d9d9d9;outline-offset:-1px}
.xg-obj.xg-ink svg{overflow:visible}
.xg-ink-replaying .xg-obj[data-ink]{visibility:hidden}
.xg-ink-surface{z-index:6}
.xg-ink-lasso{position:absolute;box-sizing:border-box;border:1px dashed var(--office-accent, #217346);pointer-events:none}
.xg-ink-replay{position:absolute;left:0;top:0;pointer-events:none;overflow:visible;z-index:7}
.xg-pivot-chart-buttons{position:absolute;inset:3px 3px auto;display:flex;gap:3px;flex-wrap:wrap;max-height:35%;overflow:auto;pointer-events:auto}
/* Field buttons are UI chrome over the chart: they follow the --office-* theme, not the chart's colours. */
.xg-pivot-chart-buttons button{max-width:100%;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;background:var(--office-surface,#f3f4f6);color:var(--office-foreground,#1f2937);border:1px solid var(--office-control-border,#8a8886);border-radius:2px;font:inherit;cursor:pointer;color-scheme:var(--office-color-scheme,light)}
.xg-pivot-chart-buttons button::after{content:' \u25BE'}
.xg-pivot-chart-buttons button[aria-disabled=true]{cursor:default;opacity:.65}
.xg-pivot-chart-buttons button:focus-visible{outline:2px solid var(--office-accent,#217346);outline-offset:-2px}
.xg-obj.xg-obj-sel{outline:1px solid #8a8a8a;outline-offset:0}
.xg-obj .xg-grip{position:absolute;width:8px;height:8px;background:#fff;border:1px solid #555;box-sizing:border-box;border-radius:50%}
@media(pointer:coarse){.xg-grip::before{content:'';position:absolute;inset:-${36 / 2}px;touch-action:none}}
.xg-obj.xg-shape svg{overflow:visible}
.xg-obj.xg-formcontrol{overflow:visible}
.xg-formcontrol svg [data-control-part]{pointer-events:auto;cursor:pointer}
.xg-formcontrol[data-control-type=button] svg{pointer-events:auto}
.xg-obj .xg-macro-button{display:block;box-sizing:border-box;width:100%;height:100%;margin:0;padding:0;border:0;background:transparent;cursor:pointer}
.xg-obj .xg-macro-button:focus-visible{outline:2px solid var(--office-accent,#217346);outline-offset:1px}
.xg-obj .xg-macro-button:active{filter:brightness(.92)}
.xg-obj .xg-drawing-action{position:absolute;inset:0;pointer-events:auto}
.xg-obj .xg-drawing-action:disabled{pointer-events:none}
.xg-fc-pop{position:absolute;left:0;z-index:5;max-height:160px;overflow:auto;background:#fff;border:1px solid #7a7a7a;box-sizing:border-box;font:12px 'Segoe UI',Arial,sans-serif}
.xg-fc-item{padding:2px 4px;cursor:pointer;white-space:nowrap}
.xg-fc-item:hover,.xg-fc-on{background:#0078d7;color:#fff}
.xg-obj-unsupported{background:repeating-linear-gradient(45deg,#f6f6f6,#f6f6f6 6px,#ececec 6px,#ececec 12px);border:1px dashed #aaa;
	font-size:11px;color:#555;display:flex;align-items:center;justify-content:center;text-align:center}
.xg-obj.xg-smartart{overflow:visible}
.xg-obj.xg-smartart office-ui-smartart{display:block;pointer-events:none}
.xg-smartart-placeholder{background:#fafafa;border:1px dashed #aaa;font-size:11px;color:#333;padding:4px;overflow:auto}
.xg-smartart-nodes{margin:0;padding-left:16px}
.xg-smartart-nodes .xg-smartart-child{margin-left:12px}
.xg-smartart-notice{display:none;position:absolute;left:0;bottom:0;padding:1px 4px;font-size:10px;background:rgba(255,255,255,.9);color:#555;border-top-right-radius:3px}
.xg-obj-sel .xg-smartart-notice,.xg-smartart-placeholder .xg-smartart-notice{display:block}
.xg-obj.xg-slicer{background:var(--sl-bg,#fff);border:1px solid var(--sl-border,#a6a6a6);overflow:hidden;
	font:12px/1.2 var(--xve-font, var(--office-font, "Segoe UI",system-ui,sans-serif));color:var(--sl-un-fg,#000)}
.xg-slicer button{font:inherit;color:inherit;margin:0;padding:0;box-sizing:border-box;cursor:pointer;touch-action:manipulation}
.xg-sl-head{display:flex;align-items:center;justify-content:space-between;box-sizing:border-box;padding:0 4px 0 8px;
	background:var(--sl-head-bg,#fff);color:var(--sl-head-fg,#000);border-bottom:1px solid var(--sl-head-line,#5b9bd5)}
.xg-sl-caption{font-weight:600;overflow:hidden;white-space:nowrap;text-overflow:ellipsis}
.xg-sl-tools{display:flex;gap:2px;flex:none}
.xg-sl-tool{width:20px;height:20px;display:flex;align-items:center;justify-content:center;background:transparent;border:1px solid transparent;border-radius:2px}
.xg-sl-tool:hover:not([disabled]){border-color:var(--sl-sel-line,#5b9bd5);background:var(--sl-sel-bg,#deebf7)}
.xg-sl-tool.xg-sl-on{background:var(--sl-sel-bg,#deebf7);border-color:var(--sl-sel-line,#5b9bd5)}
.xg-sl-tool[disabled]{opacity:.4;cursor:default}
@media(pointer:coarse){.xg-sl-tool{position:relative}.xg-sl-tool::before{content:'';position:absolute;inset:-${24 / 2}px}}
.xg-sl-body{position:absolute;overflow-x:hidden;overflow-y:auto}
.xg-sl-grid{position:relative;width:100%}
.xg-sl-item{position:absolute;display:block;text-align:left;padding:0 8px;overflow:hidden;white-space:nowrap;text-overflow:ellipsis;
	background:var(--sl-un-bg,#fff);color:var(--sl-un-fg,#000);border:1px solid var(--sl-un-line,#bfbfbf)}
.xg-sl-item:hover{background:var(--sl-hover,#eaf3fa);border-color:var(--sl-sel-line,#5b9bd5)}
.xg-sl-selected:hover,.xg-sl-selectedNoData:hover{background:var(--sl-sel-bg,#deebf7)}
.xg-sl-selected,.xg-sl-selectedNoData{background:var(--sl-sel-bg,#deebf7);color:var(--sl-sel-fg,#000);border-color:var(--sl-sel-line,#5b9bd5)}
.xg-sl-unselectedNoData,.xg-sl-selectedNoData{color:var(--sl-nd-fg,#8a8a8a)}
.xg-sl-selectedNoData{background:var(--sl-nd-bg,#f2f7fb)}
.xg-slicer button:focus-visible{outline:2px solid var(--xve-selection-border, var(--office-accent, #217346));outline-offset:-2px}
.xg-obj.xg-timeline{background:var(--sl-bg,#fff);border:1px solid var(--sl-border,#a6a6a6);overflow:hidden;
	font:12px/1.2 var(--xve-font, var(--office-font, "Segoe UI",system-ui,sans-serif));color:var(--sl-un-fg,#000)}
.xg-timeline button,.xg-timeline select{font:inherit;color:inherit;margin:0;box-sizing:border-box;cursor:pointer}
.xg-tl-head{display:flex;align-items:center;gap:8px;padding:0 4px 0 8px;border-bottom:1px solid var(--sl-head-line,#5b9bd5);box-sizing:border-box}
.xg-tl-caption{font-weight:600;overflow:hidden;white-space:nowrap;text-overflow:ellipsis}
.xg-tl-selection{flex:1;min-width:0;overflow:hidden;white-space:nowrap;text-overflow:ellipsis;color:var(--sl-nd-fg,#5a5a5a);text-align:center}
.xg-tl-level{height:22px;padding:0 4px;border:1px solid var(--sl-un-line,#bfbfbf);background:var(--sl-un-bg,#fff);border-radius:2px}
.xg-tl-body{position:absolute;overflow-x:auto;overflow-y:hidden}
.xg-tl-track{position:relative;height:100%;min-height:50px}
.xg-tl-group{position:absolute;top:0;box-sizing:border-box;padding:2px 0;border-left:1px solid var(--sl-un-line,#bfbfbf);color:var(--sl-un-fg,#000);font-weight:600;white-space:nowrap}
.xg-tl-group>span{position:sticky;left:0;padding:0 6px}
.xg-tl-cell:not(.xg-tl-on):hover{background:var(--sl-hover,#eaf3fa)}
.xg-tl-cell{position:absolute;padding:0;text-align:center;background:var(--sl-un-bg,#fff);border:1px solid var(--sl-un-line,#bfbfbf)}
.xg-tl-cell.xg-tl-on{background:var(--sl-sel-bg,#deebf7);border-color:var(--sl-sel-line,#5b9bd5)}
.xg-timeline button:focus-visible,.xg-timeline select:focus-visible{outline:2px solid var(--xve-selection-border, var(--office-accent, #217346));outline-offset:-2px}
.xg-live{position:absolute;width:1px;height:1px;overflow:hidden;clip:rect(0 0 0 0);white-space:nowrap}
/* The accessible grid: transparent, every node a 1px box, the active cell over its painted cell. */
.xg-a11y{position:absolute;inset:0;overflow:hidden;opacity:0;pointer-events:none}
.xg-a11y>div{position:absolute;left:0;top:0;width:1px;height:1px}
.xg-a11y>div>div{position:absolute;left:0;top:0;width:1px;height:1px;overflow:hidden;white-space:nowrap}
/* Forced colours: the sheet follows the system canvas, so gridlines take the system's muted text colour. */
@media (forced-colors:active){.xg-gl{background:GrayText}
.xg-fb-active{border-color:Highlight}.xg-fb-active::before{background:Highlight}
.xg-sl-selected,.xg-sl-selected:hover{forced-color-adjust:none;background:Highlight;color:HighlightText;border-color:Highlight}
.xg-pivot-chart-buttons button{background:ButtonFace;color:ButtonText;border-color:ButtonText}.xg-pivot-chart-buttons button[aria-disabled=true]{color:GrayText;opacity:1}}
`;
function installSplitBars(view) {
  let commit = (next) => {
    let session = view.ctx.session();
    session && !view.ctx.readOnly() && session.setSplit(view.sheetIndex(), next);
  }, current = () => view.sheet()?.view.split, remove = (axes) => {
    let split2 = current();
    if (!split2) return;
    let next = { ...split2 };
    for (let axis of axes) next[axis] = 0;
    commit(next.x > 0 || next.y > 0 ? next : void 0);
  }, install = (bar, axis) => {
    let other = axis === "x" ? view.barH : view.barV, pointer = -1, moved = false, position = (event) => {
      let { x, y } = view.clientToView(event.clientX, event.clientY), g = view.geometry;
      return axis === "x" ? clampSplitBar(x - g.headerW, g.cellsW, view.metrics.zoom) : clampSplitBar(y - g.headerH, g.cellsH, view.metrics.zoom);
    }, down = (event) => {
      event.button !== 0 || view.ctx.readOnly() || (event.preventDefault(), event.stopPropagation(), pointer = event.pointerId, moved = false, bar.setPointerCapture?.(event.pointerId));
    }, move = (event) => {
      event.pointerId === pointer && (moved = true, view.splitDrag = { ...view.splitDrag, [axis]: position(event) }, view.paint());
    }, up = (event) => {
      if (event.pointerId !== pointer) return;
      pointer = -1, bar.releasePointerCapture?.(event.pointerId);
      let drag = view.splitDrag;
      view.splitDrag = void 0;
      let split2 = current();
      !moved || !split2 || drag?.[axis] === void 0 || commit({ ...split2, [axis]: pxToSplit(drag[axis], view.metrics.zoom) });
    }, dbl = (event) => {
      if (event.preventDefault(), event.stopPropagation(), view.ctx.readOnly()) return;
      let rect = other.getBoundingClientRect(), onCrossing = !other.hidden && Math.abs(axis === "x" ? event.clientY - (rect.top + rect.height / 2) : event.clientX - (rect.left + rect.width / 2)) <= SPLIT_BAR;
      remove(onCrossing ? ["x", "y"] : [axis]);
    };
    return bar.addEventListener("pointerdown", down), bar.addEventListener("pointermove", move), bar.addEventListener("pointerup", up), bar.addEventListener("pointercancel", up), bar.addEventListener("dblclick", dbl), () => {
      bar.removeEventListener("pointerdown", down), bar.removeEventListener("pointermove", move), bar.removeEventListener("pointerup", up), bar.removeEventListener("pointercancel", up), bar.removeEventListener("dblclick", dbl);
    };
  }, offs = [install(view.barV, "x"), install(view.barH, "y")];
  return () => offs.forEach((off) => off());
}

// src/xlsx/grid/filter-presets.ts
var op = (label, operator) => ({
  label,
  custom: { operator }
}), dyn = (label, dynamic) => ({ label, dynamic }), MONTHS = [
  "January",
  "February",
  "March",
  "April",
  "May",
  "June",
  "July",
  "August",
  "September",
  "October",
  "November",
  "December"
];
function presetItems(kind) {
  return kind === "text" ? [
    op("Equals...", "equals"),
    op("Does Not Equal...", "notEquals"),
    { ...op("Begins With...", "beginsWith"), separatorBefore: true },
    op("Ends With...", "endsWith"),
    { ...op("Contains...", "contains"), separatorBefore: true },
    op("Does Not Contain...", "notContains"),
    { label: "Custom Filter...", custom: {}, separatorBefore: true }
  ] : kind === "number" ? [
    op("Equals...", "equals"),
    op("Does Not Equal...", "notEquals"),
    { ...op("Greater Than...", "greaterThan"), separatorBefore: true },
    op("Greater Than Or Equal To...", "greaterThanOrEqual"),
    op("Less Than...", "lessThan"),
    op("Less Than Or Equal To...", "lessThanOrEqual"),
    { label: "Between...", custom: { between: true } },
    { label: "Top 10...", top10: true, separatorBefore: true },
    { ...dyn("Above Average", "aboveAverage"), separatorBefore: true },
    dyn("Below Average", "belowAverage"),
    { label: "Custom Filter...", custom: {}, separatorBefore: true }
  ] : [
    op("Equals...", "equals"),
    { ...op("Before...", "lessThan"), separatorBefore: true },
    op("After...", "greaterThan"),
    { label: "Between...", custom: { between: true } },
    { ...dyn("Tomorrow", "tomorrow"), separatorBefore: true },
    dyn("Today", "today"),
    dyn("Yesterday", "yesterday"),
    { ...dyn("Next Week", "nextWeek"), separatorBefore: true },
    dyn("This Week", "thisWeek"),
    dyn("Last Week", "lastWeek"),
    { ...dyn("Next Month", "nextMonth"), separatorBefore: true },
    dyn("This Month", "thisMonth"),
    dyn("Last Month", "lastMonth"),
    { ...dyn("Next Quarter", "nextQuarter"), separatorBefore: true },
    dyn("This Quarter", "thisQuarter"),
    dyn("Last Quarter", "lastQuarter"),
    { ...dyn("Next Year", "nextYear"), separatorBefore: true },
    dyn("This Year", "thisYear"),
    dyn("Last Year", "lastYear"),
    { ...dyn("Year to Date", "yearToDate"), separatorBefore: true },
    {
      label: "All Dates in the Period",
      children: [
        ...[1, 2, 3, 4].map((q) => dyn(`Quarter ${q}`, `Q${q}`)),
        ...MONTHS.map((m, i) => ({
          ...dyn(m, `M${i + 1}`),
          ...i === 0 ? { separatorBefore: true } : {}
        }))
      ]
    },
    { label: "Custom Filter...", custom: {}, separatorBefore: true }
  ];
}
var presetTitle = (kind) => kind === "text" ? "Text Filters" : kind === "number" ? "Number Filters" : "Date Filters", sortLabels = (kind) => kind === "text" ? ["Sort A to Z", "Sort Z to A"] : kind === "number" ? ["Sort Smallest to Largest", "Sort Largest to Smallest"] : ["Sort Oldest to Newest", "Sort Newest to Oldest"];

// src/xlsx/grid/filter-menu.ts
var MAX_LISTED = 2e3, MONTHS2 = [
  "January",
  "February",
  "March",
  "April",
  "May",
  "June",
  "July",
  "August",
  "September",
  "October",
  "November",
  "December"
];
function openFilterMenu(view, col, anchor, onClose, refocus, target52) {
  let ctx = view.ctx, workbook = view.workbook(), sheet = view.sheet(), session = ctx.session(), filter = target52?.filter ?? sheet?.autoFilter, tableName = target52?.tableName;
  if (!workbook || !sheet || !session || !filter) return;
  let sheetIndex = view.sheetIndex(), offset = col - filter.range.start.col, model = filterMenuModel(workbook, sheet, filter, offset), name = displayText(workbook, getCell(sheet, filter.range.start.row, col)) || ctx.t("Column {name}", { name: String(col + 1) }), doc = view.doc, popup = h(doc, "div", "xg-popup xg-fmenu", {
    role: "dialog",
    "aria-label": ctx.t("Filter menu")
  }), closed = false, dismiss = (event) => {
    event.composedPath().includes(popup) || close();
  }, onKey = (event) => {
    event.key === "Escape" && (event.stopPropagation(), close(true));
  }, close = (focus = false) => {
    closed || (closed = true, doc.removeEventListener("pointerdown", dismiss, true), hideFromTopLayer(popup), popup.remove(), onClose(), focus && refocus());
  }, apply = (criteria) => {
    close(true), session.setFilterCriteria(sheetIndex, col, criteria, tableName);
  }, openDialog = (dialog, props2) => {
    close(), ctx.dialogs.open(dialog, { col, kind: model.kind, ...props2 });
  }, itemButton = (item) => {
    let wrap = h(doc, "div", item.separatorBefore ? "xg-fm-row xg-fm-sep" : "xg-fm-row"), button5 = h(doc, "button", "xg-fm-item", { type: "button", role: "menuitem" });
    if (button5.textContent = item.raw ? item.label : ctx.t(item.label), item.disabled && (button5.disabled = true), item.children) {
      button5.setAttribute("aria-haspopup", "menu"), button5.setAttribute("aria-expanded", "false"), button5.classList.add("xg-fm-parent");
      let sub = item.children;
      sub.hidden = true;
      let toggle2 = (show) => {
        sub.hidden = !show, button5.setAttribute("aria-expanded", String(show));
      };
      button5.addEventListener("click", () => toggle2(true)), button5.addEventListener("mouseenter", () => !item.disabled && toggle2(true)), wrap.addEventListener("mouseleave", () => toggle2(false)), button5.addEventListener("keydown", (event) => {
        event.key === "ArrowRight" ? toggle2(true) : event.key === "ArrowLeft" && toggle2(false);
      }), wrap.append(button5, sub);
    } else
      button5.addEventListener("click", () => item.run?.()), wrap.append(button5);
    return wrap;
  }, submenu = (items2) => {
    let box = h(doc, "div", "xg-popup xg-fm-sub", { role: "menu" });
    for (let item of items2) box.append(itemButton(item));
    return box;
  }, presetMenu = (items2) => items2.map((preset) => ({
    label: preset.label,
    ...preset.separatorBefore ? { separatorBefore: true } : {},
    ...preset.children ? { children: submenu(presetMenu(preset.children)) } : {},
    ...preset.dynamic ? { run: () => apply({ dynamic: { type: preset.dynamic } }) } : preset.top10 ? { run: () => openDialog("top10-filter", {}) } : preset.custom ? { run: () => openDialog("custom-autofilter", preset.custom) } : {}
  })), [asc, desc] = sortLabels(model.kind), sort = (descending) => () => {
    close(true), session.sortByColumn(sheetIndex, col, descending);
  }, hasColors = model.fills.length > 0 || model.fonts.some((c) => c !== "#000000") || model.icons.length > 0, top = [
    { label: asc, run: sort(false) },
    { label: desc, run: sort(true) },
    {
      label: ctx.t('Clear Filter From "{name}"', { name }),
      run: () => apply(void 0),
      disabled: !model.hasCriteria,
      raw: true,
      separatorBefore: true
    },
    {
      label: "Filter by Color",
      disabled: !hasColors,
      children: submenu([])
    },
    {
      label: presetTitle(model.kind),
      children: submenu(presetMenu(presetItems(model.kind)))
    }
  ];
  top[3].children.append(...colorSections(view, model, apply));
  for (let item of top)
    popup.append(itemButton(item));
  let checklist = checklistPanel(view, model, apply, close);
  popup.append(checklist), popup.addEventListener("keydown", onKey), popup.addEventListener("pointerdown", (event) => event.stopPropagation());
  let width = 250, left = Math.max(
    view.geometry.headerW,
    Math.min(anchor.x + anchor.w - width, view.geometry.width - width - 4)
  );
  return popup.style.width = `${width}px`, showPopupAt(view.view, popup, left, anchor.y + anchor.h + 1), doc.addEventListener("pointerdown", dismiss, true), checklist.querySelector("input[type=search]")?.focus(), { close: () => close() };
}
function colorSections(view, model, apply) {
  let { doc, ctx } = view, section = (title, colors, noFill, cell) => {
    let box = h(doc, "div", "xg-fm-colors", { role: "group", "aria-label": ctx.t(title) }), head = h(doc, "div", "xg-fm-head");
    head.textContent = ctx.t(title), box.append(head);
    let swatches = h(doc, "div", "xg-fm-swatches");
    for (let color of colors) {
      let b = h(doc, "button", "xg-fm-swatch", {
        type: "button",
        "aria-label": color,
        title: color
      });
      b.style.background = color, b.addEventListener("click", () => apply(colorFilterCriteria(color, cell))), swatches.append(b);
    }
    if (box.append(swatches), noFill) {
      let b = h(doc, "button", "xg-fm-item", { type: "button", role: "menuitem" });
      b.textContent = ctx.t(cell ? "No Fill" : "Automatic"), b.addEventListener("click", () => apply(colorFilterCriteria(void 0, cell))), box.append(b);
    }
    return box;
  }, out = [];
  (model.fills.length || model.noFill) && out.push(
    section("Filter by Cell Color", model.fills, model.noFill && model.fills.length > 0, true)
  );
  let fonts = model.fonts.filter((c) => c !== "#000000");
  if (fonts.length && out.push(section("Filter by Font Color", fonts, true, false)), model.icons.length) {
    let box = h(doc, "div", "xg-fm-colors", {
      role: "group",
      "aria-label": ctx.t("Filter by Cell Icon")
    }), head = h(doc, "div", "xg-fm-head");
    head.textContent = ctx.t("Filter by Cell Icon"), box.append(head);
    let icons = h(doc, "div", "xg-fm-swatches");
    for (let icon16 of model.icons) {
      let b = h(doc, "button", "xg-fm-swatch xg-fm-icon", {
        type: "button",
        "aria-label": `${icon16.iconSet} #${icon16.iconId + 1}`,
        title: `${icon16.iconSet} #${icon16.iconId + 1}`
      });
      b.append(svgNode(doc, iconSvg(icon16.iconSet, icon16.iconId, 16))), b.addEventListener("click", () => apply(iconFilterCriteria(icon16.iconSet, icon16.iconId))), icons.append(b);
    }
    box.append(icons), out.push(box);
  }
  return out;
}
function checklistPanel(view, model, apply, close) {
  let { doc, ctx } = view, panel3 = h(doc, "div", "xg-fm-values"), search = h(doc, "input", "xg-fm-search", {
    type: "search",
    placeholder: ctx.t("Search"),
    "aria-label": ctx.t("Search")
  }), list = h(doc, "ul", "xg-fm-list", { role: "group", "aria-label": ctx.t("Values") }), checked = new Set(model.values.filter((v) => v.checked).map((v) => v.text)), blanks = model.blanks?.checked ?? false, query = "", selectAll = h(doc, "input", "", { type: "checkbox", "aria-label": ctx.t("(Select All)") }), matches = model.values, lowered, visible = () => matches.slice(0, MAX_LISTED), showBlanks = () => !!model.blanks && (!query || "(blanks)".includes(query)), entry = (label, on, toggle2) => {
    let li = h(doc, "li"), row2 = h(doc, "label", "xg-fm-check"), box = h(doc, "input", "", { type: "checkbox" });
    box.checked = on, box.addEventListener("change", () => {
      toggle2(box.checked), sync();
    });
    let text3 = h(doc, "span");
    return text3.textContent = label, row2.append(box, text3), li.append(row2), li;
  }, tickedMatches = 0, recount = () => {
    tickedMatches = 0;
    for (let v of matches) checked.has(v.text) && tickedMatches++;
  }, tick = (v) => (on) => {
    on !== checked.has(v.text) && (on ? checked.add(v.text) : checked.delete(v.text), tickedMatches += on ? 1 : -1);
  }, sync = () => {
    let total = matches.length + (showBlanks() ? 1 : 0), on = tickedMatches + (showBlanks() && blanks ? 1 : 0);
    selectAll.checked = total > 0 && on === total, selectAll.indeterminate = on > 0 && on < total;
  }, renderDateTree = (dated) => {
    let byYear = /* @__PURE__ */ new Map();
    for (let v of dated) {
      if (!v.date) continue;
      let months = byYear.get(v.date.year);
      months || byYear.set(v.date.year, months = /* @__PURE__ */ new Map());
      let days = months.get(v.date.month);
      days || months.set(v.date.month, days = []), days.push(v);
    }
    for (let [year, months] of [...byYear].sort((a, b) => a[0] - b[0])) {
      let yearVals = [...months.values()].flat(), yearLi = h(doc, "li", "xg-fm-tree-year"), yearDetails = h(doc, "details"), yearSummary = h(doc, "summary", "xg-fm-check"), yearBox = h(doc, "input", "", { type: "checkbox" }), yearOn = yearVals.filter((v) => checked.has(v.text)).length;
      yearBox.checked = yearOn === yearVals.length, yearBox.indeterminate = yearOn > 0 && yearOn < yearVals.length, yearBox.addEventListener("change", () => {
        for (let v of yearVals)
          yearBox.checked ? checked.add(v.text) : checked.delete(v.text);
        render();
      });
      let yearLabel = h(doc, "span");
      yearLabel.textContent = String(year), yearSummary.append(yearBox, yearLabel);
      let monthUl = h(doc, "ul", "xg-fm-tree-months");
      for (let [month, days] of [...months].sort((a, b) => a[0] - b[0])) {
        let monthLi = h(doc, "li", "xg-fm-tree-month"), monthDetails = h(doc, "details"), monthSummary = h(doc, "summary", "xg-fm-check"), monthBox = h(doc, "input", "", { type: "checkbox" }), monthOn = days.filter((v) => checked.has(v.text)).length;
        monthBox.checked = monthOn === days.length, monthBox.indeterminate = monthOn > 0 && monthOn < days.length, monthBox.addEventListener("change", () => {
          for (let v of days)
            monthBox.checked ? checked.add(v.text) : checked.delete(v.text);
          render();
        });
        let monthLabel = h(doc, "span");
        monthLabel.textContent = MONTHS2[month - 1] ?? String(month), monthSummary.append(monthBox, monthLabel);
        let dayUl = h(doc, "ul", "xg-fm-tree-days");
        for (let v of days)
          dayUl.append(
            entry(String(v.date?.day ?? v.text), checked.has(v.text), (on) => {
              on ? checked.add(v.text) : checked.delete(v.text), render();
            })
          );
        monthDetails.append(monthSummary, dayUl), monthLi.append(monthDetails), monthUl.append(monthLi);
      }
      yearDetails.append(yearSummary, monthUl), yearLi.append(yearDetails), list.append(yearLi);
    }
  }, render = () => {
    recount(), list.replaceChildren();
    let shown3 = visible();
    if (!query && model.kind === "date" && shown3.some((v) => v.date)) {
      let dated = shown3.filter((v) => v.date), plain = shown3.filter((v) => !v.date);
      renderDateTree(dated);
      for (let v of plain) list.append(entry(v.text, checked.has(v.text), tick(v)));
    } else
      for (let v of shown3) list.append(entry(v.text, checked.has(v.text), tick(v)));
    if (showBlanks() && list.append(entry(ctx.t("(Blanks)"), blanks, (on) => blanks = on)), matches.length > MAX_LISTED) {
      let more = h(doc, "li", "xg-fm-empty");
      more.textContent = ctx.t(
        "Showing the first {shown} of {total} values. Search to narrow the list.",
        { shown: String(MAX_LISTED), total: String(matches.length) }
      ), list.prepend(more);
    }
    if (!list.childElementCount) {
      let empty = h(doc, "li", "xg-fm-empty");
      empty.textContent = ctx.t("(No values)"), list.append(empty);
    }
    sync();
  };
  selectAll.addEventListener("change", () => {
    for (let v of matches)
      selectAll.checked ? checked.add(v.text) : checked.delete(v.text);
    showBlanks() && (blanks = selectAll.checked), render();
  }), search.addEventListener("input", () => {
    if (query = search.value.trim().toLowerCase(), query) {
      let texts = lowered ??= model.values.map((v) => v.text.toLowerCase());
      matches = model.values.filter((_, i) => texts[i].includes(query));
    } else matches = model.values;
    checked.clear();
    for (let v of matches) checked.add(v.text);
    blanks = showBlanks(), render();
  });
  let all = h(doc, "label", "xg-fm-check xg-fm-all"), allText = h(doc, "span");
  allText.textContent = ctx.t("(Select All)"), all.append(selectAll, allText);
  let buttons = h(doc, "div", "xg-fm-buttons"), ok2 = h(doc, "button", "xg-fm-ok", { type: "button" });
  ok2.textContent = ctx.t("OK");
  let cancel = h(doc, "button", "", { type: "button" });
  return cancel.textContent = ctx.t("Cancel"), ok2.addEventListener("click", () => {
    apply(
      query ? { values: [...checked], ...blanks && showBlanks() ? { blank: true } : {} } : checklistCriteria(model, checked, blanks)
    );
  }), cancel.addEventListener("click", () => close(true)), search.addEventListener("keydown", (event) => {
    event.key === "Enter" && ok2.click();
  }), buttons.append(ok2, cancel), panel3.append(search, all, list, buttons), render(), panel3;
}

// src/xlsx/grid/filter-buttons.ts
var FilterButtons = class {
  #view;
  #refocus;
  #buttons = /* @__PURE__ */ new Map();
  #targets = /* @__PURE__ */ new Map();
  #menu;
  #openKey = "";
  constructor(view, refocus) {
    this.#view = view, this.#refocus = refocus, view.hooks.add(() => this.position());
  }
  get isOpen() {
    return !!this.#menu;
  }
  #button(key) {
    let button5 = this.#buttons.get(key);
    if (button5) return button5;
    let view = this.#view;
    return button5 = h(view.doc, "button", "xg-fb", { type: "button", "aria-haspopup": "dialog" }), button5.addEventListener("pointerdown", (event) => {
      event.preventDefault(), event.stopPropagation(), this.#openKey === key ? this.close() : this.#openByKey(key);
    }), button5.addEventListener("keydown", (event) => {
      (event.key === "Enter" || event.key === " " || event.key === "ArrowDown") && (event.preventDefault(), event.stopPropagation(), this.#openByKey(key));
    }), view.view.append(button5), this.#buttons.set(key, button5), button5;
  }
  /** Positions the buttons for the sheet AutoFilter and table headers on screen, removing the rest. */
  position() {
    let view = this.#view, sheet = view.sheet(), g = view.geometry;
    if (!sheet || view.ctx.readOnly()) {
      this.#clear();
      return;
    }
    let sources = [];
    sheet.autoFilter && sources.push({ filter: sheet.autoFilter });
    for (let table of sheet.tables) {
      if (!table.headerRow) continue;
      let filter = tableAutoFilter(table) ?? { range: tableFilterBounds(table) };
      sources.push({ filter, tableName: table.name });
    }
    if (!sources.length) {
      this.#clear();
      return;
    }
    let used = /* @__PURE__ */ new Set();
    this.#targets.clear();
    for (let target52 of sources) {
      let { filter } = target52, row2 = filter.range.start.row;
      if (view.metrics.rowHeight(row2) !== 0)
        for (let col = filter.range.start.col; col <= filter.range.end.col; col++) {
          let key = `${row2}:${col}`;
          if (used.has(key)) continue;
          let column = filter.columns?.find((c) => c.offset === col - filter.range.start.col);
          if (column?.hiddenButton || view.metrics.colWidth(col) === 0) continue;
          let box = g.rangeBox({ start: { row: row2, col }, end: { row: row2, col } }), frozenCol = col < g.fCols, frozenRow = row2 < g.fRows, minX = g.headerW + (frozenCol ? 0 : g.frozenW), minY = g.headerH + (frozenRow ? 0 : g.frozenH);
          if (box.x < minX || box.y < minY || box.x + box.w > g.width || box.y + box.h > g.height)
            continue;
          let size = Math.min(
            Math.max(13, Math.round(17 * (view.metrics.zoom / 100))),
            box.h,
            box.w
          ), button5 = this.#button(key);
          used.add(key), this.#targets.set(key, { key, row: row2, col, target: target52 }), place(button5, box.x + box.w - size - 1, box.y + box.h - size - 1, size, size);
          let active2 = hasFilterCriteria(column);
          toggleClass(button5, "xg-fb-active", active2), button5.setAttribute(
            "aria-label",
            view.ctx.t(active2 ? "Filter drop-down (filtered)" : "Filter drop-down")
          );
        }
    }
    for (let [key, button5] of this.#buttons)
      used.has(key) || (key === this.#openKey && this.close(), button5.remove(), this.#buttons.delete(key));
  }
  #openByKey(key) {
    let entry = this.#targets.get(key);
    entry && this.openTarget(entry.row, entry.col, entry.target);
  }
  /** Opens the sheet AutoFilter drop-down for `col` (or the first table covering `col`). */
  open(col) {
    let sheet = this.#view.sheet();
    if (!sheet) return;
    if (sheet.autoFilter && col >= sheet.autoFilter.range.start.col && col <= sheet.autoFilter.range.end.col) {
      this.openTarget(sheet.autoFilter.range.start.row, col, { filter: sheet.autoFilter });
      return;
    }
    let table = sheet.tables.find(
      (t) => t.headerRow && col >= t.range.start.col && col <= t.range.end.col
    );
    if (table) {
      let filter = tableAutoFilter(table) ?? { range: tableFilterBounds(table) };
      this.openTarget(table.range.start.row, col, { filter, tableName: table.name });
    }
  }
  openTarget(row2, col, target52) {
    let view = this.#view;
    this.close();
    let box = view.geometry.rangeBox({
      start: { row: row2, col },
      end: { row: row2, col }
    }), key = `${row2}:${col}`;
    this.#openKey = key, this.#menu = openFilterMenu(
      view,
      col,
      box,
      () => {
        this.#menu = void 0, this.#openKey = "";
      },
      this.#refocus,
      target52
    ), this.#menu || (this.#openKey = "");
  }
  close() {
    this.#menu?.close(), this.#menu = void 0, this.#openKey = "";
  }
  #clear() {
    this.close();
    for (let button5 of this.#buttons.values()) button5.remove();
    this.#buttons.clear(), this.#targets.clear();
  }
  destroy() {
    this.#clear();
  }
};
var textOf = (value) => value === null ? "" : typeof value == "boolean" ? value ? "TRUE" : "FALSE" : isCellError(value) ? value.error : String(value);
function columnPickList(view, row2, col, limit = 500) {
  let sheet = view.sheet();
  if (!sheet) return [];
  let seen = /* @__PURE__ */ new Set();
  for (let dir of [-1, 1])
    for (let r = row2 + dir, n = 0; r >= 0 && n < 5e3; r += dir, n++) {
      let text3 = textOf(getValue(sheet, r, col));
      if (!text3 || (seen.add(text3), seen.size >= limit)) break;
    }
  return [...seen].sort((a, b) => a.localeCompare(b));
}
var ValidationList = class {
  arrow;
  #view;
  #popup;
  #onDone;
  constructor(view, onDone) {
    this.#view = view, this.#onDone = onDone, this.arrow = h(view.doc, "div", "xg-dd", {
      role: "button",
      "aria-label": view.ctx.t("Open the list of values")
    }), this.arrow.hidden = true, this.arrow.addEventListener("pointerdown", (event) => {
      event.preventDefault(), event.stopPropagation(), this.#popup ? this.close() : this.open(false);
    }), view.view.append(this.arrow), view.hooks.add(() => this.position());
  }
  #options() {
    let view = this.#view, workbook = view.workbook(), session = view.ctx.session(), { row: row2, col } = view.ctx.selection.get().active;
    if (workbook)
      return listValidationOptions(workbook, view.sheetIndex(), row2, col, {
        evaluate: (formula, at) => session ? session.calc.evaluate(formula, at) : null
      });
  }
  position() {
    let view = this.#view, workbook = view.workbook(), { row: row2, col } = view.ctx.selection.get().active, rule2 = workbook ? validationAt(workbook, view.sheetIndex(), row2, col) : void 0, show = !view.ctx.readOnly() && rule2?.type === "list" && rule2.showDropDown !== false;
    if (this.arrow.hidden = !show, !show) {
      this.close();
      return;
    }
    let box = view.geometry.rangeBox(view.activeRange()), size = Math.max(13, Math.round(17 * (view.metrics.zoom / 100)));
    place(this.arrow, box.x + box.w + 1, box.y + box.h - size, size, size);
  }
  get isOpen() {
    return !!this.#popup;
  }
  /** Opens the list; `pick` falls back to the column's values when there is no list rule. */
  open(pick) {
    let view = this.#view;
    if (view.ctx.readOnly()) return false;
    let { row: row2, col } = view.ctx.selection.get().active, items2 = this.#options() ?? (pick ? columnPickList(view, row2, col) : void 0);
    if (!items2) return false;
    this.close();
    let doc = view.doc, popup = h(doc, "div", "xg-popup"), list = h(doc, "ul", "xg-list", {
      role: "listbox",
      tabindex: "0",
      "aria-label": view.ctx.t("List of values")
    }), sheet = view.sheet(), current = sheet ? textOf(getValue(sheet, row2, col)) : "", active2 = Math.max(0, items2.indexOf(current)), options = items2.map((item, index) => {
      let option = h(doc, "li", "", { role: "option", id: `xg-opt-${index}` });
      return option.textContent = item, option.addEventListener("pointerdown", (event) => {
        event.preventDefault(), this.#choose(item);
      }), list.append(option), option;
    }), mark = () => {
      options.forEach((o, i) => o.setAttribute("aria-selected", String(i === active2))), list.setAttribute("aria-activedescendant", `xg-opt-${active2}`);
      let option = options[active2];
      if (!option) return;
      let top = option.offsetTop;
      (top < list.scrollTop || top + option.offsetHeight > list.scrollTop + list.clientHeight) && centreInList(list, option);
    };
    if (list.addEventListener("keydown", (event) => {
      if (event.stopPropagation(), event.key === "ArrowDown") active2 = Math.min(items2.length - 1, active2 + 1);
      else if (event.key === "ArrowUp") active2 = Math.max(0, active2 - 1);
      else if (event.key === "Enter" || event.key === "Tab") {
        let item = items2[active2];
        item !== void 0 && this.#choose(item);
      } else if (event.key === "Escape") this.close(true);
      else return;
      event.preventDefault(), mark();
    }), popup.append(list), !items2.length) {
      let empty = h(doc, "li", "", { role: "option", "aria-disabled": "true" });
      empty.textContent = view.ctx.t("(No values)"), list.append(empty);
    }
    let box = view.geometry.rangeBox(view.activeRange());
    return popup.style.minWidth = `${box.w + 18}px`, showPopupAt(view.view, popup, box.x, box.y + box.h + 1, box.y - 1), this.#popup = popup, mark(), list.focus({ preventScroll: true }), true;
  }
  #choose(value) {
    let view = this.#view, session = view.ctx.session(), { row: row2, col } = view.ctx.selection.get().active;
    this.close(true), session?.setCellInput(view.sheetIndex(), row2, col, value);
  }
  close(refocus = false) {
    this.#popup && hideFromTopLayer(this.#popup), this.#popup?.remove(), this.#popup = void 0, refocus && this.#onDone();
  }
};
var TAG_HEIGHT = 16, REMOTE_TAG_MS = 2500, RemoteLayer = class {
  constructor(doc) {
    this.doc = doc;
    this.element = h(doc, "div", "xg-remote-layer");
  }
  doc;
  element;
  #nodes = [];
  /** Per node: where its peer's selection was last drawn, and the timer that settles its tag. */
  #seen = /* @__PURE__ */ new WeakMap();
  render(boxes) {
    boxes.forEach((box, index) => {
      let node = this.#nodes[index];
      node || (node = h(this.doc, "div", "xg-remote"), node.append(h(this.doc, "span", "xg-remote-tag")), this.#nodes.push(node), this.element.append(node)), node.hidden = false, place(node, box.x - 1, box.y - 1, box.w + 1, box.h + 1), node.style.borderColor = box.color, node.dataset.clientId = String(box.clientId), node.dataset.tag = box.tag, node.title = box.name;
      let tag = node.firstElementChild;
      tag.textContent = box.label, tag.style.backgroundColor = box.color, this.#settle(node, `${box.clientId}:${box.x},${box.y},${box.w},${box.h}`);
    });
    for (let i = boxes.length; i < this.#nodes.length; i++) {
      let node = this.#nodes[i];
      node && (node.hidden = true);
    }
  }
  /** Shows the tag again whenever the outline moves (plane pixels: scrolling does not move it). */
  #settle(node, key) {
    let seen = this.#seen.get(node);
    if (seen?.key === key) return;
    seen?.timer && clearTimeout(seen.timer), delete node.dataset.settled;
    let timer = setTimeout(() => {
      node.dataset.settled = "";
    }, REMOTE_TAG_MS);
    this.#seen.set(node, { key, timer });
  }
  dispose() {
    for (let node of this.#nodes) clearTimeout(this.#seen.get(node)?.timer);
    this.element.remove();
  }
};
function installRemoteSelections(view) {
  let ctx = view.ctx, layers = QUADRANTS.map((q) => {
    let layer = new RemoteLayer(view.doc);
    return view.quads[q].plane.append(layer.element), layer;
  }), hook = () => {
    let peers = ctx.remoteSelections?.() ?? [], boxes = peers.length ? layoutRemoteSelections(view.metrics, peers, {
      sheet: view.sheetIndex(),
      maxRow: view.extentRow,
      maxCol: view.extentCol,
      tagHeight: TAG_HEIGHT
    }) : [];
    for (let layer of layers) layer.render(boxes);
  };
  view.hooks.add(hook);
  let stop = ctx.onRemoteSelectionsChange?.(() => view.schedule());
  return hook(), () => {
    stop?.(), view.hooks.delete(hook);
    for (let layer of layers) layer.dispose();
  };
}
var AUDIT_CSS = `
.xga-layer{position:absolute;inset:0;pointer-events:none;z-index:3;overflow:hidden}
.xga-layer svg{position:absolute;inset:0;width:100%;height:100%;overflow:hidden}
`, SVG3 = "http://www.w3.org/2000/svg", BLUE = "#1f4e9e", RED = "#c00000", BLACK = "#201f1e", ICON = 22;
function installAuditArrows(view) {
  let doc = view.doc, layer = h(doc, "div", "xga-layer", { "data-part": "audit-arrows" }), svg = doc.createElementNS(SVG3, "svg");
  layer.append(svg), view.view.append(layer);
  let node = (name, attrs) => {
    let n = doc.createElementNS(SVG3, name);
    for (let [k, v] of Object.entries(attrs)) n.setAttribute(k, String(v));
    return n;
  }, arrow = (x1, y1, x2, y2, color, dashed) => {
    let out = [], line = node("line", { x1, y1, x2, y2, stroke: color, "stroke-width": 1.5 });
    dashed && line.setAttribute("stroke-dasharray", "4 3"), out.push(line);
    let angle = Math.atan2(y2 - y1, x2 - x1), spread = 0.45, size = 8;
    return out.push(
      node("polygon", {
        points: `${x2},${y2} ${x2 - size * Math.cos(angle - spread)},${y2 - size * Math.sin(angle - spread)} ${x2 - size * Math.cos(angle + spread)},${y2 - size * Math.sin(angle + spread)}`,
        fill: color
      })
    ), out;
  }, sheetIcon = (x, y) => {
    let g = node("g", {});
    return g.append(
      node("rect", {
        x,
        y,
        width: ICON,
        height: ICON * 0.8,
        fill: "#fff",
        stroke: BLACK,
        "stroke-width": 1
      }),
      node("path", {
        d: `M${x} ${y + 5}h${ICON}M${x} ${y + 10}h${ICON}M${x + 7} ${y}v${ICON * 0.8}M${x + 14} ${y}v${ICON * 0.8}`,
        stroke: BLACK,
        "stroke-width": 0.8,
        fill: "none"
      })
    ), g;
  }, visible = (b) => {
    let g = view.geometry;
    return b.x + b.w > g.headerW && b.y + b.h > g.headerH && b.x < g.width && b.y < g.height;
  }, draw = (a, out) => {
    let g = view.geometry, sheet = view.sheetIndex(), color = a.error ? RED : BLUE, toBox = g.rangeBox({ start: a.to, end: a.to });
    if (a.offSheet) {
      if (a.kind === "precedents" && a.to.sheet === sheet) {
        if (!visible(toBox)) return;
        let cy = toBox.y + toBox.h / 2, ix = Math.max(g.headerW + 2, toBox.x - 70);
        out.push(
          sheetIcon(ix, cy - ICON * 0.4),
          ...arrow(ix + ICON, cy, toBox.x + 2, cy, BLACK, true)
        );
      } else if (a.kind === "dependents" && a.from.sheet === sheet) {
        let fromBox2 = g.rangeBox(a.from.range);
        if (!visible(fromBox2)) return;
        let cy = fromBox2.y + fromBox2.h / 2, ix = fromBox2.x + fromBox2.w + 50;
        out.push(
          node("circle", { cx: fromBox2.x + fromBox2.w - 4, cy, r: 3, fill: BLACK }),
          ...arrow(fromBox2.x + fromBox2.w - 4, cy, ix, cy, BLACK, true),
          sheetIcon(ix, cy - ICON * 0.4)
        );
      }
      return;
    }
    if (a.from.sheet !== sheet || a.to.sheet !== sheet) return;
    let fromBox = g.rangeBox(a.from.range);
    if (!visible(fromBox) && !visible(toBox)) return;
    let first = g.rangeBox({ start: a.from.range.start, end: a.from.range.start });
    (a.from.range.start.row !== a.from.range.end.row || a.from.range.start.col !== a.from.range.end.col) && out.push(
      node("rect", {
        x: fromBox.x,
        y: fromBox.y,
        width: fromBox.w,
        height: fromBox.h,
        fill: "none",
        stroke: color,
        "stroke-width": 1.5
      })
    );
    let sx = first.x + Math.min(first.w, 12) / 2 + 2, sy = first.y + first.h / 2, tx = toBox.x + toBox.w / 2, ty = toBox.y + toBox.h / 2, dx = tx - sx, dy = ty - sy, len = Math.hypot(dx, dy) || 1, trim = Math.min(toBox.w, toBox.h) / 2, ex = len > trim ? tx - dx / len * trim : tx, ey = len > trim ? ty - dy / len * trim : ty;
    out.push(
      node("circle", { cx: sx, cy: sy, r: 3, fill: color }),
      ...arrow(sx, sy, ex, ey, color, false)
    );
  }, hook = () => {
    let arrows = auditState(view.ctx).arrows;
    if (!arrows.length) {
      svg.firstChild && svg.replaceChildren();
      return;
    }
    let out = [];
    for (let a of arrows) draw(a, out);
    svg.replaceChildren(...out);
  };
  view.hooks.add(hook);
  let off = onAuditChange(view.ctx, () => view.schedule());
  return () => {
    view.hooks.delete(hook), off(), layer.remove();
  };
}
var PAGE_BREAK_CSS = `
.xgpb-layer{position:absolute;inset:0;pointer-events:none;z-index:3;overflow:hidden}
.xgpb-layer[hidden]{display:none}
.xgpb-shade{position:absolute;background:color-mix(in srgb,var(--office-muted-foreground,#808080) 32%,transparent)}
.xgpb-area{position:absolute;box-sizing:border-box;border:2px solid var(--office-accent,#2b579a)}
.xgpb-mark{position:absolute;display:flex;align-items:center;justify-content:center;overflow:hidden;
	font:700 clamp(28px,6vw,72px)/1 var(--xve-font,var(--office-font,system-ui,sans-serif));color:color-mix(in srgb,var(--office-muted-foreground,#808080) 42%,transparent);white-space:nowrap}
.xgpb-line{position:absolute;pointer-events:none;background:var(--office-accent,#2b579a)}
.xgpb-line.xgpb-auto{background:none}
.xgpb-line.xgpb-auto.xgpb-row{border-top:2px dashed var(--office-accent,#2b579a)}
.xgpb-line.xgpb-auto.xgpb-col{border-left:2px dashed var(--office-accent,#2b579a)}
.xgpb-grab{position:absolute;pointer-events:auto;z-index:1;touch-action:none}
.xgpb-grab.xgpb-row{cursor:ns-resize}
.xgpb-grab.xgpb-col{cursor:ew-resize}
.xgpb-ghost{position:absolute;pointer-events:none;background:color-mix(in srgb,var(--office-accent,#2b579a) 55%,transparent);z-index:2}
`, GRAB = 8;
function installPageBreakPreview(view) {
  let doc = view.doc, layer = h(doc, "div", "xgpb-layer", { "data-part": "page-break-preview" });
  layer.hidden = true;
  let ghost = h(doc, "div", "xgpb-ghost");
  ghost.hidden = true, view.view.append(layer);
  let cache, dragging = false, active2 = () => view.sheet()?.view?.mode === "pageBreakPreview", preview = () => {
    let workbook = view.workbook(), sheet = view.sheetIndex();
    if (!workbook) return;
    if (cache?.key === workbook && cache.sheet === sheet) return cache.preview;
    let result;
    try {
      result = pageBreakPreview(workbook, sheet);
    } catch {
      result = void 0;
    }
    return cache = { key: workbook, sheet, preview: result }, result;
  }, offModel = view.ctx.onModelChange(() => cache = void 0), target52 = (grab, clientX, clientY) => {
    let g = view.geometry, { x, y } = view.clientToView(clientX, clientY);
    if (grab.kind === "line" ? grab.line.axis === "col" : grab.edge === "left" || grab.edge === "right") {
      let col = g.colAtX(x);
      return x > g.colX(col) + view.metrics.colWidth(col) / 2 ? col + 1 : col;
    }
    let row2 = g.rowAtY(y);
    return y > g.rowY(row2) + view.metrics.rowHeight(row2) / 2 ? row2 + 1 : row2;
  }, apply = (grab, boundary) => {
    let session = view.ctx.session(), data = preview();
    if (!session || !data) return;
    let sheet = view.sheetIndex();
    if (grab.kind === "line") {
      let edits = planBreakDrag(data, grab.line, boundary);
      if (!edits.length) {
        data.fit && view.ctx.toast(
          view.ctx.t("Page breaks are set automatically while Fit to pages is on."),
          "info"
        );
        return;
      }
      session.batch("Move page break", () => {
        for (let edit of edits) session.setPageBreak(sheet, edit.axis, edit.before, edit.present);
      });
      return;
    }
    if (!data.area) return;
    let last = grab.edge === "bottom" || grab.edge === "right", next = resizePrintArea(data.area, grab.edge, last ? boundary - 1 : boundary);
    next && session.setPageSetup(sheet, { printArea: next });
  }, grabHandle = (grab, x, y, w, h2, axis) => {
    let node = h(doc, "div", `xgpb-grab xgpb-${axis}`);
    return place(node, x, y, w, h2), node.addEventListener("pointerdown", (event) => {
      if (event.button !== 0 || view.ctx.readOnly()) return;
      event.preventDefault(), event.stopPropagation(), node.setPointerCapture?.(event.pointerId), dragging = true, ghost.hidden = false, layer.append(ghost);
      let boundary = -1, move = (e) => {
        boundary = target52(grab, e.clientX, e.clientY);
        let g = view.geometry;
        axis === "row" ? place(ghost, g.headerW, g.rowY(boundary) - 1, g.cellsW, 3) : place(ghost, g.colX(boundary) - 1, g.headerH, 3, g.cellsH);
      }, finish = (e, commit) => {
        node.removeEventListener("pointermove", move), node.removeEventListener("pointerup", up), node.removeEventListener("pointercancel", cancel), dragging = false, ghost.hidden = true, commit && boundary >= 0 && apply(grab, boundary), view.schedule();
      }, up = (e) => finish(e, true), cancel = (e) => finish(e, false);
      node.addEventListener("pointermove", move), node.addEventListener("pointerup", up), node.addEventListener("pointercancel", cancel);
    }), node;
  }, hook = () => {
    if (dragging) return;
    let data = active2() ? preview() : void 0;
    if (layer.hidden = !data, !data) {
      layer.replaceChildren();
      return;
    }
    let g = view.geometry, out = [], x0 = g.headerW, y0 = g.headerH, x1 = g.width, y1 = g.height, clamp = (v, lo, hi) => Math.min(hi, Math.max(lo, v));
    if (data.area) {
      let box = g.rangeBox(data.area), ax0 = clamp(box.x, x0, x1), ay0 = clamp(box.y, y0, y1), ax1 = clamp(box.x + box.w, x0, x1), ay1 = clamp(box.y + box.h, y0, y1);
      for (let [x, y, w, hh] of [
        [x0, y0, x1 - x0, ay0 - y0],
        [x0, ay1, x1 - x0, y1 - ay1],
        [x0, ay0, ax0 - x0, ay1 - ay0],
        [ax1, ay0, x1 - ax1, ay1 - ay0]
      ]) {
        if (w <= 0 || hh <= 0) continue;
        let shade = h(doc, "div", "xgpb-shade");
        place(shade, x, y, w, hh), out.push(shade);
      }
      let border = h(doc, "div", "xgpb-area");
      place(border, box.x - 1, box.y - 1, box.w + 2, box.h + 2), out.push(border);
      let edges = [
        ["top", box.x, box.y - GRAB / 2, box.w, GRAB, "row"],
        ["bottom", box.x, box.y + box.h - GRAB / 2, box.w, GRAB, "row"],
        ["left", box.x - GRAB / 2, box.y, GRAB, box.h, "col"],
        ["right", box.x + box.w - GRAB / 2, box.y, GRAB, box.h, "col"]
      ];
      for (let [edge2, x, y, w, hh, axis] of edges)
        x + w < x0 || y + hh < y0 || x > x1 || y > y1 || out.push(grabHandle({ kind: "edge", edge: edge2 }, x, y, w, hh, axis));
    }
    for (let page of data.pages) {
      let box = g.rangeBox(page.range), mark = h(doc, "div", "xgpb-mark"), mx = clamp(box.x, x0, x1), my = clamp(box.y, y0, y1);
      place(mark, mx, my, clamp(box.x + box.w, x0, x1) - mx, clamp(box.y + box.h, y0, y1) - my), mark.textContent = view.ctx.t("Page {number}", { number: page.number }), out.push(mark);
    }
    for (let line of data.lines) {
      let row2 = line.axis === "row", where = row2 ? g.rowY(line.before) : g.colX(line.before);
      if (where < (row2 ? y0 : x0) || where > (row2 ? y1 : x1)) continue;
      let area = data.area ? g.rangeBox(data.area) : void 0, from = row2 ? area?.x ?? x0 : area?.y ?? y0, length = row2 ? area?.w ?? x1 - x0 : area?.h ?? y1 - y0, mark = h(
        doc,
        "div",
        `xgpb-line xgpb-${line.axis} ${line.manual ? "xgpb-manual" : "xgpb-auto"}`
      );
      row2 ? place(mark, from, where - 1, length, line.manual ? 3 : 0) : place(mark, where - 1, from, line.manual ? 3 : 0, length), out.push(mark), out.push(
        row2 ? grabHandle({ kind: "line", line }, from, where - GRAB / 2, length, GRAB, "row") : grabHandle({ kind: "line", line }, where - GRAB / 2, from, GRAB, length, "col")
      );
    }
    layer.replaceChildren(...out);
  };
  return view.hooks.add(hook), () => {
    view.hooks.delete(hook), offModel(), layer.remove();
  };
}
var structuralKinds = /* @__PURE__ */ new Set(["structure", "sheets", "view", "undo", "redo", "batch"]);
function mountGrid(ctx, container) {
  ensureStyle(ctx.root, "xg", GRID_CSS), ensureStyle(ctx.root, "xgpb", PAGE_BREAK_CSS), ensureStyle(ctx.root, "xga", AUDIT_CSS);
  let view = new GridView(ctx, container), selection = new GridSelection(view), editor = new CellEditor(view, (move) => {
    move !== "none" && selection.advance(move);
  }), sink = editor.field.input, drawings = new DrawingLayer(view), list = new ValidationList(view, () => editor.focus()), filters = new FilterButtons(view, () => editor.focus()), a11y = new GridA11y(view, sink, () => editor.editing), wasEditing = false, offEditing = editor.bridge.onChange((state) => {
    state.editing !== wasEditing && (wasEditing = state.editing, a11y.sync());
  }), removeRemote = installRemoteSelections(view), removePageBreaks = installPageBreakPreview(view), removeSplitBars = installSplitBars(view), removeAuditArrows = installAuditArrows(view), marqueeSheet = -1, clipboard = createGridClipboard({
    ctx,
    sink,
    isEditing: () => editor.editing,
    setMarquee(range2, sheet) {
      marqueeSheet = sheet, view.overlay.copyRange = range2, view.schedule();
    },
    selectRange(range2) {
      selection.set({
        sheet: view.sheetIndex(),
        active: { ...range2.start },
        anchor: { ...range2.start },
        ranges: [range2]
      });
    }
  }), openFilterAtActive = () => {
    let filter = view.sheet()?.autoFilter, { row: row2, col } = ctx.selection.get().active;
    return !filter || row2 !== filter.range.start.row || col < filter.range.start.col || col > filter.range.end.col ? false : (filters.open(col), true);
  }, keyHost = {
    view,
    selection,
    editor,
    openCellMenu: () => openMenuAtActive(view, () => editor.focus()),
    openValidationList: () => openFilterAtActive() || list.open(true),
    clearMarquee: () => clipboard.clearMarquee(),
    prepareCopy: (cut) => clipboard.prepareNativeCopy(cut)
  }, onKey = (event) => {
    if (editor.editing) return editorKeyDown(keyHost, event);
    if (event.isTrusted && event.ctrlKey && !event.metaKey && !event.altKey && !event.isComposing && !event.defaultPrevented && /^\p{L}$/u.test(event.key)) {
      let letter = event.shiftKey ? event.key.toUpperCase() : event.key.toLowerCase(), name = ctx.macroShortcut?.(letter);
      if (name && (event.repeat || ctx.runAssignedMacro?.(name))) {
        event.preventDefault(), event.stopPropagation();
        return;
      }
    }
    drawingKeyDown(ctx, drawings, event) || readyKeyDown(keyHost, event);
  };
  sink.addEventListener("keydown", onKey);
  let disposers = [
    wirePointer({
      view,
      selection,
      editor,
      followLink: (row2, col) => followLink(view, selection, row2, col),
      fill(source, target52) {
        ctx.session()?.fill(view.sheetIndex(), source, target52), selection.set({ ...selection.get(), ranges: [target52] });
      },
      inking: (event) => inkWiring.inking(event)
    }),
    wireTooltips(view),
    installNotePopups(view),
    wireMenus(view, () => editor.focus())
  ];
  view.corner.addEventListener("pointerdown", (event) => {
    event.preventDefault(), event.stopPropagation(), !(editor.editing && !editor.commit("none", false)) && (selection.all(), editor.focus());
  }), view.view.addEventListener("pointerdown", (event) => {
    event.target.closest(".xg-obj") || drawings.deselect();
  }), ctx.commands.registerAll(
    gridCommands({
      clipboard,
      cancelEdit: () => editor.cancel(),
      isEditing: () => editor.editing,
      selectAll: () => selection.all(),
      openValidationList: () => openFilterAtActive() || list.open(true)
    })
  );
  let shownSheet = view.sheet(), shownWorkbook = view.workbook(), shownReferenceStyle = shownWorkbook?.refMode, restoreSelection = () => {
    let sheet = view.sheet(), index = view.sheetIndex(), fromFile = sheet?.view.selection;
    fromFile?.ranges.length ? ctx.selection.set({
      sheet: index,
      active: fromFile.active,
      anchor: fromFile.active,
      ranges: fromFile.ranges
    }) : ctx.selection.set(selectCell(index, sheet, { row: 0, col: 0 }));
  }, onSelection = (next) => {
    a11y.update(next), view.schedule(), ctx.requestRender();
  }, offSelection = ctx.selection.onChange(onSelection), onModel = (change) => {
    let workbook = view.workbook(), sheet = view.sheet(), referenceStyleChanged = shownReferenceStyle !== workbook?.refMode;
    if (shownReferenceStyle = workbook?.refMode, drawings.invalidate(), workbook !== shownWorkbook || sheet !== shownSheet) {
      editor.editing && editor.end(), marqueeSheet >= 0 && clipboard.clearMarquee();
      let sameSheet = !!sheet && sheet.name === shownSheet?.name;
      shownWorkbook = workbook, shownSheet = sheet;
      let { scrollLeft, scrollTop } = view.scroller, keepScroll = sameSheet && change?.keepScroll === true, { extentRow, extentCol } = view;
      if (view.scroller.scrollLeft = 0, view.scroller.scrollTop = 0, view.rebuild(), ctx.selection.get().sheet !== view.sheetIndex() || !workbook ? restoreSelection() : a11y.update(ctx.selection.get()), keepScroll) {
        view.ensureExtent(extentRow - 30, extentCol - 10), view.scroller.scrollLeft = scrollLeft, view.scroller.scrollTop = scrollTop, view.schedule();
        return;
      }
      let top = sheet?.view.topLeft;
      top && view.showTopLeft(top);
      return;
    }
    let kind = typeof change == "object" && change && "kind" in change ? String(change.kind) : "";
    typeof change == "object" && change !== null && change.structural === true || structuralKinds.has(kind) || !kind ? view.rebuild() : view.invalidate(), referenceStyleChanged && a11y.update(ctx.selection.get());
  }, offModel = ctx.onModelChange(onModel), resize2 = typeof ResizeObserver > "u" ? void 0 : new ResizeObserver(() => view.schedule());
  resize2?.observe(view.root);
  let inkWiring = wireGridInk(view), controller = {
    focus: () => editor.focus(),
    scrollTo: (address) => view.reveal(address.row, address.col),
    invalidate: () => view.invalidate(),
    beginEdit(initialText) {
      initialText === void 0 ? editor.begin({ mode: "edit" }) : editor.begin({ mode: "enter", text: initialText });
    },
    commitEdit: () => editor.commit("none", false),
    cancelEdit: () => editor.cancel(),
    isEditing: () => editor.editing,
    measureText: (text3, font) => view.measurer.measure(text3, font),
    remeasure: () => {
      view.measurer.clear(), drawings.redraw(), view.invalidate();
    },
    clipboard,
    zoom: () => view.zoom(),
    setZoom: (percent) => view.setZoom(percent),
    splitAt: (active2) => view.splitAt(active2),
    mode: () => editor.bridge.state().mode,
    closePopups: () => {
      list.close(), filters.close(), drawings.closeDropDown();
    },
    ink: () => inkWiring.ink
  };
  return ctx.attachGrid(controller), ctx.selection.get().sheet !== view.sheetIndex() && restoreSelection(), a11y.update(ctx.selection.get()), a11y.sync(), () => {
    offSelection(), offEditing(), offModel(), resize2?.disconnect(), sink.removeEventListener("keydown", onKey);
    for (let dispose of disposers) dispose();
    clipboard.destroy(), list.close(), filters.destroy(), drawings.destroy(), inkWiring.destroy(), editor.destroy(), a11y.destroy(), removeRemote(), removePageBreaks(), removeSplitBars(), removeAuditArrows(), view.destroy();
  };
}
var ICON_X = '<svg width="14" height="14" viewBox="0 0 14 14" aria-hidden="true"><path d="M3.5 3.5l7 7M10.5 3.5l-7 7" stroke="currentColor" stroke-width="1.3"/></svg>', ICON_CHECK = '<svg width="14" height="14" viewBox="0 0 14 14" aria-hidden="true"><path d="M2.5 7.5l3 3 6-7" fill="none" stroke="currentColor" stroke-width="1.3"/></svg>', ICON_CHEVRON = '<svg width="10" height="10" viewBox="0 0 10 10" aria-hidden="true"><path d="M2 3.5l3 3 3-3" fill="none" stroke="currentColor" stroke-width="1.2"/></svg>';
function iconButton2(doc, className, label, svg) {
  let button5 = h(doc, "button", `xfb-btn ${className}`, {
    type: "button",
    "aria-label": label,
    title: label
  });
  return button5.innerHTML = svg, button5;
}
function createFormulaInput(ctx, doc, bar) {
  let t = ctx.t, bridge = editBridge(ctx), actions = h(doc, "div", "xfb-actions"), cancel = iconButton2(doc, "xfb-cancel", t("Cancel"), ICON_X), enter = iconButton2(doc, "xfb-enter", t("Enter"), ICON_CHECK), fx = h(doc, "button", "xfb-btn xfb-fx", {
    type: "button",
    "aria-label": t("Insert Function"),
    title: t("Insert Function")
  });
  fx.innerHTML = '<i aria-hidden="true"></i>', actions.append(cancel, enter, fx);
  let field2 = createFormulaField(doc, "xfb-input", t("Formula Bar"), () => {
    let state = bridge.state();
    return state.editing ? state.r1c1 ? state.address : void 0 : ctx.workbook()?.refMode === "R1C1" ? ctx.selection.get().active : void 0;
  }), expand = h(doc, "button", "xfb-btn xfb-expand", {
    type: "button",
    "aria-label": t("Expand Formula Bar"),
    title: t("Expand Formula Bar"),
    "aria-expanded": "false"
  });
  expand.innerHTML = ICON_CHEVRON, bar.append(actions, field2.root, expand);
  let assist = createFunctionAssist(doc, bar, t), input = field2.input, showCell = () => {
    let wb = ctx.workbook(), { sheet, active: active2 } = ctx.selection.get();
    field2.setText(wb ? cellInputText(wb, sheet, active2.row, active2.col) : "", 0);
  }, refresh = () => {
    let state = bridge.state(), ro = ctx.readOnly() || !ctx.session();
    input.readOnly = ro, fx.disabled = ro, bar.classList.toggle("xfb-editing", state.editing), state.editing || showCell(), updateCellSpellcheck(input, ctx, state.editing && !ro);
  }, anchor = () => {
    let box = field2.root.getBoundingClientRect();
    return { left: box.left, top: box.top, bottom: box.bottom };
  }, updateAssist = () => assist.update(field2, anchor()), onBridge = (state, origin) => {
    bar.classList.toggle("xfb-editing", state.editing), state.editing ? origin !== "bar" && (field2.setText(state.text, state.caret), assist.close()) : (assist.close(), showCell()), updateCellSpellcheck(input, ctx, state.editing && !ctx.readOnly());
  }, begin = () => {
    bridge.state().editing || ctx.readOnly() || !ctx.session() || bridge.begin({
      mode: "edit",
      source: "bar",
      text: input.value,
      caret: input.selectionEnd ?? input.value.length
    });
  }, onInput = () => {
    bridge.state().editing || begin(), bridge.state().editing && (bridge.update(input.value, input.selectionEnd ?? input.value.length, "bar"), updateAssist());
  }, onKey = (event) => {
    if (event.stopPropagation(), assist.handleKey(event, field2)) return;
    let editing16 = bridge.state().editing;
    if (event.key === "Escape") {
      event.preventDefault(), editing16 ? bridge.cancel() : showCell(), ctx.grid()?.focus();
      return;
    }
    if (event.key === "Enter" && event.altKey) {
      if (event.preventDefault(), input.readOnly) return;
      let next = splice(input.value, input.selectionStart ?? 0, input.selectionEnd ?? 0, `
`);
      field2.setText(next.text, next.caret), onInput();
      return;
    }
    if (editing16)
      if (event.key === "F4") {
        let state = bridge.state(), next = toggleAbsolute(
          input.value,
          input.selectionEnd ?? state.caret,
          state.r1c1 ? state.address : void 0
        );
        if (!next) return;
        event.preventDefault(), field2.setText(next.text, next.caret), onInput();
      } else event.key === "Enter" ? (event.preventDefault(), event.ctrlKey || event.metaKey ? bridge.commit("none", true) : bridge.commit(event.shiftKey ? "up" : "down")) : event.key === "Tab" && (event.preventDefault(), bridge.commit(event.shiftKey ? "left" : "right"));
  }, onCaret = () => {
    bridge.state().editing && (bridge.update(input.value, input.selectionEnd ?? input.value.length, "bar"), updateAssist());
  }, onFx = async () => {
    if (ctx.readOnly() || !ctx.session()) return;
    let { sheet, active: active2 } = ctx.selection.get(), name = await ctx.dialogs.open("insert-function", { sheet, address: active2 });
    if (name !== void 0 && typeof name != "string") return;
    let text3 = typeof name == "string" && name ? `=${name.toUpperCase()}(` : "=";
    bridge.state().editing ? bridge.update(text3, text3.length, "bar") : bridge.begin({ text: text3, mode: "edit", source: "bar", caret: text3.length }), field2.setText(bridge.state().editing ? bridge.state().text : text3), input.focus();
  }, onExpand = () => {
    let open = !bar.classList.contains("xfb-expanded");
    bar.classList.toggle("xfb-expanded", open), expand.setAttribute("aria-expanded", String(open));
    let label = t(open ? "Collapse Formula Bar" : "Expand Formula Bar");
    expand.setAttribute("aria-label", label), expand.title = label;
  }, keepFocus = (event) => event.preventDefault(), onCancel = () => bridge.cancel(), onEnter = () => bridge.commit("none"), onFxClick = () => {
    onFx();
  };
  input.addEventListener("focus", begin), input.addEventListener("mousedown", begin), input.addEventListener("input", onInput), input.addEventListener("keydown", onKey), input.addEventListener("keyup", onCaret), input.addEventListener("click", onCaret), input.addEventListener("blur", () => assist.close());
  for (let button5 of [cancel, enter, fx, expand]) button5.addEventListener("mousedown", keepFocus);
  cancel.addEventListener("click", onCancel), enter.addEventListener("click", onEnter), fx.addEventListener("click", onFxClick), expand.addEventListener("click", onExpand);
  let offBridge = bridge.onChange(onBridge);
  return refresh(), {
    field: field2,
    assist,
    refresh,
    destroy() {
      offBridge(), assist.destroy(), actions.remove(), field2.root.remove(), expand.remove();
    }
  };
}
var isFocused = (node) => node.getRootNode().activeElement === node;
function createNameBox(ctx, doc) {
  let t = ctx.t, root = h(doc, "div", "xfb-namebox"), input = h(doc, "input", "xfb-name", {
    part: "name-box",
    type: "text",
    role: "combobox",
    "aria-label": t("Name Box"),
    "aria-expanded": "false",
    "aria-autocomplete": "none",
    spellcheck: "false"
  }), toggle2 = h(doc, "button", "xfb-name-toggle", {
    type: "button",
    "aria-label": t("Defined names"),
    tabindex: "-1"
  });
  toggle2.innerHTML = '<svg width="10" height="10" viewBox="0 0 10 10" aria-hidden="true"><path d="M2 3.5l3 3 3-3" fill="none" stroke="currentColor" stroke-width="1.2"/></svg>';
  let list = h(doc, "ul", "xfb-name-list", { role: "listbox", "aria-label": t("Defined names") });
  list.hidden = true, root.append(input, toggle2, list);
  let current = () => {
    let wb = ctx.workbook(), selection = ctx.selection.get(), only = selection.ranges.length === 1 ? selection.ranges[0] : void 0;
    if (wb && only) {
      let name = nameForRange(wb, selection.sheet, only);
      if (name) return name;
    }
    return wb?.refMode === "R1C1" ? formatR1C1Address(selection.active) : formatAddress(selection.active);
  }, refresh = () => {
    isFocused(input) || (input.value = current());
  }, go = (sheet, range2) => {
    sheet !== ctx.activeSheet() && ctx.setActiveSheet(sheet);
    let active2 = { ...range2.start };
    ctx.selection.set({ sheet, active: active2, anchor: { ...range2.start }, ranges: [range2] }), ctx.grid()?.scrollTo(active2), ctx.grid()?.focus();
  }, submit = () => {
    let wb = ctx.workbook(), session = ctx.session();
    if (!wb) return;
    let result = resolveNameBox(wb, ctx.activeSheet(), input.value, ctx.selection.get().active);
    if (result.kind === "go")
      go(result.sheet, result.range);
    else if (result.kind === "define" && session && !ctx.readOnly()) {
      let selection = ctx.selection.get(), range2 = selection.ranges[0], sheet = wb.sheets[selection.sheet];
      if (!range2 || !sheet) return;
      session.setDefinedName({ name: result.name, formula: absoluteReference(sheet.name, range2) }), input.value = result.name, ctx.grid()?.focus();
    } else {
      ctx.toast(t("Reference isn't valid."), "warning"), input.select();
      return;
    }
    input.value = current();
  }, closeList = () => {
    list.hidden = true, input.setAttribute("aria-expanded", "false");
  }, openList2 = () => {
    let wb = ctx.workbook();
    list.replaceChildren();
    let sheet = ctx.activeSheet(), names = wb ? nameBoxNames(wb, sheet) : [];
    for (let named of names) {
      let item = h(doc, "li", "xfb-name-item", { role: "option" });
      item.textContent = named.name, item.addEventListener("mousedown", (event) => {
        event.preventDefault(), closeList(), input.value = named.name, submit();
      }), list.append(item);
    }
    if (!names.length) {
      let empty = h(doc, "li", "xfb-name-empty", { "aria-disabled": "true" });
      empty.textContent = t("No defined names"), list.append(empty);
    }
    list.hidden = false, input.setAttribute("aria-expanded", "true");
  }, onKey = (event) => {
    event.key === "Enter" ? (event.preventDefault(), closeList(), submit()) : event.key === "Escape" ? (event.preventDefault(), closeList(), input.value = current(), ctx.grid()?.focus()) : event.key === "ArrowDown" && event.altKey && (event.preventDefault(), openList2()), findShortcut(event, isMacPlatform())?.global || event.stopPropagation();
  }, onFocus = () => input.select(), onBlur = () => {
    closeList(), input.value = current();
  }, onToggle = (event) => {
    event.preventDefault(), list.hidden ? openList2() : closeList(), input.focus();
  };
  return input.addEventListener("keydown", onKey), input.addEventListener("focus", onFocus), input.addEventListener("blur", onBlur), toggle2.addEventListener("mousedown", onToggle), refresh(), {
    root,
    input,
    refresh,
    destroy() {
      input.removeEventListener("keydown", onKey), input.removeEventListener("focus", onFocus), input.removeEventListener("blur", onBlur), toggle2.removeEventListener("mousedown", onToggle), root.remove();
    }
  };
}

// src/xlsx/formula-bar/styles.ts
var FORMULA_BAR_CSS = `
.xfb{position:relative;display:flex;align-items:stretch;gap:0;min-height:26px;padding:3px 6px;box-sizing:border-box;background:var(--xve-background, var(--office-background, #fff));border-bottom:1px solid var(--xve-border, var(--office-border, #e1dfdd));font:var(--office-font-size,13px)/var(--office-line-height,1.4) var(--xve-font, var(--office-font, system-ui, sans-serif));color:var(--xve-foreground, var(--office-foreground, #252423))}
.xfb-namebox{position:relative;display:flex;align-items:center;width:110px;flex:none;border:1px solid var(--xve-input, var(--office-control-border, #8a8886));border-radius:var(--xve-radius, var(--office-radius, 2px));background:var(--xve-background, var(--office-background, #fff))}
.xfb-name{flex:1;min-width:0;border:0;outline:0;background:transparent;color:inherit;font:inherit;padding:0 4px;height:20px}
.xfb-namebox:focus-within{border-color:var(--xve-ring, var(--office-ring, #217346))}
/* Recolouring a hairline border is not a focus indicator: against the border it replaces it stays
   under 3:1 (WCAG 1.4.11), and in a dark theme it all but disappears. The box takes the shared
   ring, inset so the Name Box and the formula bar do not overlap each other. */
.xfb-namebox:focus-within,.xfb-input:focus-within{outline:var(--office-focus-width, 2px) solid var(--xve-ring, var(--office-ring, #217346));outline-offset:calc(-1 * var(--office-focus-width, 2px))}
.xfb-name-toggle{border:0;background:transparent;color:inherit;width:16px;height:20px;padding:0;display:flex;align-items:center;justify-content:center;cursor:pointer}
.xfb-name-list{position:absolute;left:-1px;top:100%;z-index:50;min-width:100%;max-height:240px;overflow:auto;margin:2px 0 0;padding:2px 0;list-style:none;background:var(--xve-popover, var(--office-popover, #fff));border:1px solid var(--xve-border, var(--office-border, #c8c6c4));box-shadow:0 4px 12px rgba(0,0,0,.16)}
.xfb-name-item{padding:3px 8px;cursor:default;white-space:nowrap}
.xfb-name-item:hover{background:var(--xve-accent, var(--office-selected, #e1dfdd))}
.xfb-name-empty{padding:3px 8px;color:var(--xve-muted-foreground, var(--office-muted-foreground, #605e5c))}
.xfb-actions{display:flex;align-items:center;flex:none;padding:0 4px;margin-left:4px;border-left:1px solid var(--xve-border, var(--office-border, #e1dfdd))}
.xfb-btn{border:0;background:transparent;color:inherit;width:24px;height:22px;padding:0;display:flex;align-items:center;justify-content:center;border-radius:var(--xve-radius, var(--office-radius, 2px));cursor:pointer}
.xfb-btn:hover:not(:disabled){background:var(--xve-accent, var(--office-selected, #edebe9))}
.xfb-btn:disabled{opacity:.45;cursor:default}
.xfb-cancel,.xfb-enter{display:none}
.xfb-editing .xfb-cancel,.xfb-editing .xfb-enter{display:flex}
.xfb-fx i{font-family:Cambria,'Times New Roman',serif;font-size:13px}
.xfb-fx i::before{content:'fx'}
.xfb-input{flex:1;min-width:0;height:20px;border:1px solid var(--xve-input, var(--office-control-border, #8a8886));border-radius:var(--xve-radius, var(--office-radius, 2px))}
.xfb-input:focus-within{border-color:var(--xve-ring, var(--office-ring, #217346))}
.xfb-expanded .xfb-input{height:76px}
.xfb-expand{align-self:flex-start;flex:none;margin-left:2px}
.xfb-expanded .xfb-expand svg{transform:rotate(180deg)}
.xfb .xg-field{position:relative;overflow:hidden}
.xfb .xg-field-backdrop,.xfb .xg-field-input{position:absolute;inset:0;box-sizing:border-box;margin:0;border:0;padding:1px 4px;font:var(--office-font-size,13px)/var(--office-line-height,1.4) var(--xve-font, var(--office-font, system-ui, sans-serif));white-space:pre-wrap;word-wrap:break-word;overflow:hidden}
.xfb .xg-field-backdrop{color:var(--xve-foreground, var(--office-foreground, #252423));pointer-events:none;visibility:hidden}
.xfb .xg-field-input{resize:none;outline:0;background:transparent;color:inherit}
.xfb-expanded .xg-field-input{overflow:auto}
.xfb .xg-formula .xg-field-backdrop{visibility:visible}
.xfb .xg-formula .xg-field-input{color:transparent;caret-color:var(--xve-foreground, var(--office-foreground, #252423))}

@media ${TOUCH_CONTROL_MEDIA}{
.xfb{min-height:${52}px}
.xfb-btn,.xfb-name-toggle{min-width:${44}px;min-height:${44}px}
.xfb-namebox{height:${44}px;width:104px;min-width:104px}
.xfb-name,.xfb-input{height:${44}px}
.xfb .xg-field-input{font-size:16px;line-height:24px;padding-top:9px}
.xfb-name-item{min-height:${44}px;display:flex;align-items:center}
}
`;
function mountFormulaBar(ctx, container) {
  let doc = container.ownerDocument;
  ensureStyle(ctx.root, "xfb", FORMULA_BAR_CSS);
  let bar = h(doc, "div", "xfb", {
    part: "formula-bar",
    role: "group",
    "aria-label": ctx.t("Formula Bar")
  }), nameBox = createNameBox(ctx, doc);
  bar.append(nameBox.root);
  let formula = createFormulaInput(ctx, doc, bar);
  container.append(bar);
  let refresh = () => {
    nameBox.refresh(), formula.refresh();
  }, offSelection = ctx.selection.onChange(refresh), offModel = ctx.onModelChange(refresh);
  return () => {
    offSelection(), offModel(), formula.destroy(), nameBox.destroy(), bar.remove();
  };
}

// src/xlsx/sheet-tabs/drag.ts
function dropTarget(visible, from, slot) {
  if (!visible.length) return from;
  let last = visible[visible.length - 1] ?? from, before = slot < visible.length ? visible[slot] ?? last + 1 : last + 1;
  return before > from ? before - 1 : before;
}
function wireTabDrag2(host) {
  let { strip } = host;
  return wireTabDrag({
    area: strip,
    tabs: () => [...strip.querySelectorAll(".xst-tab")],
    tabSelector: ".xst-tab",
    canDrag: (tab) => host.enabled() && tab.dataset.sheet !== void 0,
    draggingClass: "xst-dragging",
    markerClass: "xst-marker",
    markerParent: strip,
    markerBox: strip,
    drop(tab, slot) {
      let from = Number(tab.dataset.sheet), to = dropTarget(host.visible(), from, slot);
      to !== from && host.move(from, to);
    }
  });
}
function startRename(ctx, tab, index, done) {
  let session = ctx.session(), sheet = session?.workbook.sheets[index];
  if (!session || !sheet || ctx.readOnly() || session.workbook.structureLocked) return;
  let doc = tab.ownerDocument, input = h(doc, "input", "xst-rename", {
    type: "text",
    "aria-label": ctx.t("Sheet name")
  });
  input.value = sheet.name;
  let label = tab.querySelector(".xst-label");
  label && (label.hidden = true), tab.append(input);
  let finished = false, finish = (renamed) => {
    finished || (finished = true, input.remove(), label && (label.hidden = false), done(renamed));
  }, commit = () => {
    if (finished) return true;
    let name = input.value.trim();
    if (name === sheet.name)
      return finish(false), true;
    let problem = validateSheetName(session.workbook, name, index);
    return problem ? (ctx.toast(ctx.t(problem), "warning"), input.focus(), input.select(), false) : (session.renameSheet(index, name), finish(true), true);
  }, cancel = () => finish(false);
  input.addEventListener("keydown", (event) => {
    event.stopPropagation(), event.key === "Enter" ? (event.preventDefault(), commit()) : event.key === "Escape" && (event.preventDefault(), cancel());
  }), input.addEventListener("blur", () => {
    !finished && !commit() && cancel();
  });
  for (let type of ["click", "dblclick", "pointerdown"])
    input.addEventListener(type, (event) => event.stopPropagation());
  return input.focus(), input.select(), { input, commit, cancel };
}
var visibleSheetIndices = (workbook) => workbook.sheets.flatMap((sheet, index) => sheet.state === "visible" ? [index] : []);
function renderTabs(doc, strip, options) {
  let { workbook, active: active2, focusable } = options, previous = /* @__PURE__ */ new Map();
  for (let node of [...strip.children].filter(
    (node2) => node2.classList.contains("xst-tab")
  ))
    node.dataset.sheet !== void 0 && previous.set(node.dataset.sheet, node);
  let tabs2 = visibleSheetIndices(workbook).map((index) => {
    let sheet = workbook.sheets[index], isActive = index === active2, tab = previous.get(String(index)) ?? h(doc, "button", "xst-tab", { type: "button", role: "tab" });
    tab.className = "xst-tab", tab.removeAttribute("style"), tab.setAttribute("aria-selected", String(isActive)), tab.setAttribute("tabindex", index === focusable ? "0" : "-1"), tab.dataset.sheet = String(index), tab.classList.toggle("xst-active", isActive);
    let color = resolveColor(sheet.tabColor, workbook.theme);
    color && (tab.classList.add("xst-colored"), tab.style.setProperty("--xst-color", color));
    let label = [...tab.children].find((node) => node.classList.contains("xst-label")) ?? h(doc, "span", "xst-label");
    return label.textContent !== sheet.name && (label.textContent = sheet.name), tab.title = sheet.name, label.parentNode !== tab && tab.prepend(label), tab;
  });
  (tabs2.some((tab, i) => strip.children[i] !== tab) || strip.children.length !== tabs2.length) && strip.replaceChildren(...tabs2);
}
var tabFor = (strip, sheet) => strip.querySelector(`.xst-tab[data-sheet="${sheet}"]`);
function sheetOf(node) {
  let value = node?.closest?.(".xst-tab")?.dataset.sheet;
  return value === void 0 ? void 0 : Number(value);
}

// src/xlsx/sheet-tabs/styles.ts
var TABS_CSS = `
.xst {
	display: flex;
	align-items: stretch;
	height: 32px;
	box-sizing: border-box;
	border-top: 1px solid var(--xve-border, var(--office-border, #e1dfdd));
	background: var(--xve-secondary, var(--office-surface, #f3f2f1));
	color: var(--xve-foreground, var(--office-foreground, #242424));
	font: var(--office-font-size, 13px)/var(--office-line-height, 1.4) var(--xve-font, var(--office-font, system-ui, sans-serif));
	-webkit-user-select: none;
	user-select: none;
	overflow: hidden;
}
.xst-nav {
	display: flex;
	align-items: center;
	gap: 2px;
	padding: 0 4px;
	flex: none;
}
.xst-btn {
	display: inline-flex;
	align-items: center;
	justify-content: center;
	width: 28px;
	height: 26px;
	padding: 0;
	border: 0;
	border-radius: 4px;
	background: transparent;
	color: inherit;
	font: inherit;
	font-size: 14px;
	cursor: pointer;
}
.xst-btn:hover:not(:disabled) { background: var(--xve-accent, var(--office-selected, #e1dfdd)); }
.xst-btn:disabled { color: var(--xve-muted-foreground, var(--office-muted-foreground, #a19f9d)); cursor: default; }
.xst-btn:focus-visible, .xst-tab:focus-visible {
	outline: 2px solid var(--xve-ring, var(--office-ring, #616161));
	outline-offset: -2px;
}
.xst-btn[hidden] { display: none; }
.xst-strip {
	position: relative;
	display: flex;
	align-items: stretch;
	flex: 1;
	min-width: 0;
	overflow: hidden;
	scroll-behavior: smooth;
}
.xst-tab {
	position: relative;
	display: inline-flex;
	align-items: center;
	flex: none;
	max-width: 240px;
	padding: 0 14px;
	border: 0;
	border-right: 1px solid var(--xve-border, var(--office-border, #e1dfdd));
	background: transparent;
	color: inherit;
	font: inherit;
	white-space: nowrap;
	cursor: pointer;
}
.xst-tab:hover:not(.xst-active) { background: var(--xve-accent, var(--office-selected, #e9e8e7)); }
.xst-tab .xst-label { overflow: hidden; text-overflow: ellipsis; }
.xst-tab::after {
	content: '';
	position: absolute;
	left: 8px;
	right: 8px;
	bottom: 2px;
	height: 3px;
	border-radius: 2px;
	background: var(--xst-color, transparent);
}
.xst-tab.xst-colored:not(.xst-active) {
	background: color-mix(in srgb, var(--xst-color) 22%, transparent);
}
.xst-tab.xst-active {
	background: var(--xve-card, var(--office-background, #ffffff));
	color: var(--xve-selection-border, var(--office-accent-ink, var(--office-accent, #217346)));
	font-weight: 600;
}
.xst-tab.xst-active::after {
	background: var(--xve-selection-border, var(--office-accent, #217346));
}
.xst-tab.xst-active.xst-colored::after { background: var(--xst-color); }
.xst-tab.xst-dragging { opacity: 0.6; }
.xst-rename {
	width: 120px;
	height: 22px;
	box-sizing: border-box;
	padding: 0 4px;
	border: 1px solid var(--xve-selection-border, var(--office-accent, #217346));
	border-radius: 2px;
	font: inherit;
	color: var(--xve-foreground, var(--office-foreground, #242424));
	background: var(--xve-sheet-bg, var(--office-paper, #ffffff));
}
.xst-marker {
	position: absolute;
	top: 4px;
	bottom: 4px;
	width: 2px;
	margin-left: -1px;
	background: var(--xve-selection-border, var(--office-accent, #217346));
	pointer-events: none;
}
@media ${TOUCH_CONTROL_MEDIA} {
.xst{height:${48}px}
.xst-btn{width:${44}px;height:${44}px}
.xst-tab{min-width:${44}px;min-height:${44}px}
}
/* Forced colours: the active sheet is a system-highlighted tab, not weight alone. */
@media (forced-colors: active) {
.xst-tab.xst-active{forced-color-adjust:none;background:Highlight;color:HighlightText}
.xst-tab.xst-active::after,.xst-tab.xst-active.xst-colored::after{background:HighlightText}
}
`;

// src/xlsx/sheet-tabs/index.ts
function mountSheetTabs(ctx, container) {
  let doc = container.ownerDocument;
  ensureStyle(ctx.root, "xst", TABS_CSS);
  let root = h(doc, "div", "xst", { part: "sheet-tabs" }), nav = h(doc, "div", "xst-nav"), button5 = (cls, text3, label) => {
    let node = h(doc, "button", `xst-btn ${cls}`, {
      type: "button",
      "aria-label": ctx.t(label),
      title: ctx.t(label)
    });
    return node.textContent = text3, node;
  }, prev = button5("xst-prev", "\u25C2", "Scroll to the previous sheet"), next = button5("xst-next", "\u25B8", "Scroll to the next sheet"), add = button5("xst-add", "+", "New sheet");
  nav.append(prev, next, add);
  let strip = h(doc, "div", "xst-strip", { role: "tablist", "aria-label": ctx.t("Sheets") });
  root.append(nav, strip), container.append(root);
  let focusable = ctx.activeSheet(), renaming, editable = () => {
    let session = ctx.session();
    return !!session && !ctx.readOnly() && !session?.workbook.structureLocked;
  }, scrollIntoView = (sheet) => {
    let tab = tabFor(strip, sheet);
    if (!tab) return;
    let left = tab.offsetLeft, right = left + tab.offsetWidth;
    left < strip.scrollLeft ? strip.scrollLeft = left : right > strip.scrollLeft + strip.clientWidth && (strip.scrollLeft = right - strip.clientWidth);
  }, render = () => {
    if (renaming) return;
    let workbook = ctx.workbook(), active2 = ctx.activeSheet();
    if (add.hidden = !editable(), !workbook) {
      strip.replaceChildren();
      return;
    }
    let visible = visibleSheetIndices(workbook);
    visible.includes(focusable) || (focusable = visible.includes(active2) ? active2 : visible[0] ?? 0), renderTabs(doc, strip, { workbook, active: active2, focusable }), scrollIntoView(active2);
  }, activate = (sheet) => {
    focusable = sheet, ctx.activeSheet() !== sheet && ctx.setActiveSheet(sheet), render();
  }, rename = (sheet) => {
    if (!editable()) return;
    activate(sheet);
    let tab = tabFor(strip, sheet);
    tab && (renaming = startRename(ctx, tab, sheet, () => {
      renaming = void 0, render(), tabFor(strip, sheet)?.focus();
    }));
  }, openMenu2 = (sheet, x, y) => {
    if (activate(sheet), !ctx.workbook()) return;
    let input = { kind: "tab", sheet, rename: () => rename(sheet) }, build = () => menuEntries(ctx, input);
    openContextMenu(ctx, build(), x, y, {
      restoreFocus: () => tabFor(strip, sheet)?.focus(),
      offer: { input, build },
      above: strip.getBoundingClientRect().top,
      ...hostMenu(ctx, "sheetTab", sheet)
    });
  };
  strip.addEventListener("click", (event) => {
    let sheet = sheetOf(event.target);
    sheet !== void 0 && !renaming && activate(sheet);
  }), strip.addEventListener("dblclick", (event) => {
    let sheet = sheetOf(event.target);
    sheet !== void 0 && !renaming && rename(sheet);
  }), strip.addEventListener("contextmenu", (event) => {
    let sheet = sheetOf(event.target);
    sheet === void 0 || renaming || (event.preventDefault(), openMenu2(sheet, event.clientX, event.clientY));
  }), strip.addEventListener("keydown", (event) => {
    let sheet = sheetOf(event.target), workbook = ctx.workbook();
    if (sheet === void 0 || !workbook || renaming) return;
    let visible = visibleSheetIndices(workbook), at = visible.indexOf(sheet), focusAt = (i) => {
      let target53 = visible[Math.max(0, Math.min(visible.length - 1, i))];
      if (target53 !== void 0) {
        focusable = target53;
        for (let tab of strip.querySelectorAll(".xst-tab"))
          tab.tabIndex = tab.dataset.sheet === String(target53) ? 0 : -1;
        scrollIntoView(target53), tabFor(strip, target53)?.focus();
      }
    }, target52 = {
      ArrowLeft: at - 1,
      ArrowRight: at + 1,
      Home: 0,
      End: visible.length - 1
    }[event.key], menuKey = event.key === "ContextMenu" || event.key === "F10" && event.shiftKey;
    if (!(target52 === void 0 && !menuKey && !["Enter", " ", "F2"].includes(event.key)))
      if (event.preventDefault(), event.stopPropagation(), target52 !== void 0) focusAt(target52);
      else if (event.key === "F2") rename(sheet);
      else if (menuKey) {
        let box = event.target.getBoundingClientRect();
        openMenu2(sheet, box.left, box.top);
      } else
        activate(sheet), tabFor(strip, sheet)?.focus();
  }), strip.addEventListener(
    "wheel",
    (event) => {
      let delta = Math.abs(event.deltaX) > Math.abs(event.deltaY) ? event.deltaX : event.deltaY;
      delta && (event.preventDefault(), strip.scrollLeft += delta);
    },
    { passive: false }
  );
  let scrollBy = (dir) => {
    let tabs2 = [...strip.querySelectorAll(".xst-tab")], left = strip.scrollLeft;
    if (dir > 0) {
      let tab = tabs2.find((t) => t.offsetLeft > left + 1);
      strip.scrollLeft = tab ? tab.offsetLeft : left;
    } else {
      let tab = [...tabs2].reverse().find((t) => t.offsetLeft < left - 1);
      strip.scrollLeft = tab ? tab.offsetLeft : 0;
    }
  };
  prev.addEventListener("click", () => scrollBy(-1)), next.addEventListener("click", () => scrollBy(1)), add.addEventListener("click", () => {
    let session = ctx.session();
    if (!(!session || !editable()))
      try {
        let name = nextSheetName(session.workbook, sheetBaseName(ctx.t)), index = session.addSheet(name, ctx.activeSheet() + 1);
        activate(index);
      } catch (error) {
        ctx.toast(ctx.t(error instanceof Error ? error.message : String(error)), "warning");
      }
  });
  let disposeDrag = wireTabDrag2({
    strip,
    enabled: () => editable() && !renaming,
    visible: () => {
      let workbook = ctx.workbook();
      return workbook ? visibleSheetIndices(workbook) : [];
    },
    move: (from, to) => {
      try {
        ctx.session()?.moveSheet(from, to), activate(to);
      } catch (error) {
        ctx.toast(ctx.t(error instanceof Error ? error.message : String(error)), "warning");
      }
    }
  }), disposeModel = ctx.onModelChange(() => render());
  return render(), () => {
    renaming?.cancel(), disposeModel(), disposeDrag(), root.remove();
  };
}
function pageRects(layout, metrics, range2) {
  let rects = [];
  for (let page of layout.pages) {
    let rows = page.rows.filter((r) => r >= range2.start.row && r <= range2.end.row), cols = page.columns.filter((c) => c >= range2.start.col && c <= range2.end.col);
    if (!rows.length || !cols.length) continue;
    let a = pageViewCellRect(layout, metrics, page.number, rows[0], cols[0]), b = pageViewCellRect(layout, metrics, page.number, rows.at(-1), cols.at(-1));
    a && b && rects.push({ x: a.x, y: a.y, width: b.x + b.width - a.x, height: b.y + b.height - a.y });
  }
  return rects;
}
function createPageLayoutClipboard(options) {
  let { ctx, root, busy, repaint } = options, clipboard, detach = () => {
  };
  return {
    marquee() {
      let shown3 = clipboard?.marquee();
      return shown3 && shown3.sheet === ctx.activeSheet() ? shown3 : void 0;
    },
    bind() {
      let next = ctx.grid()?.clipboard;
      if (next === clipboard) return;
      if (detach(), clipboard = next, !next) return void (detach = () => {
      });
      let detachEvents = next.attach(root, (event) => event.target === root && !busy()), offMarquee = next.onMarquee(repaint);
      detach = () => {
        detachEvents(), offMarquee();
      };
    },
    handleKey(event) {
      if (!clipboard) return false;
      if (event.key === "Escape")
        return clipboard.clearMarquee() ? (event.preventDefault(), true) : false;
      let key = event.key.toLowerCase();
      return (event.ctrlKey || event.metaKey) && !event.altKey && !event.shiftKey && (key === "c" || key === "x") ? (event.preventDefault(), clipboard.writeSystem(key === "x"), true) : false;
    },
    destroy() {
      detach(), detach = () => {
      }, clipboard = void 0;
    }
  };
}
var SECTIONS = ["left", "center", "right"], SECTION_LABELS = {
  left: "Left section",
  center: "Center section",
  right: "Right section"
}, pageNumber = (o, page) => (o.ctx.workbook()?.sheets[o.sheetIndex]?.pageSetup?.firstPageNumber ?? 1) + page.number - 1;
function renderBand(o, page, kind) {
  let sheet = o.ctx.workbook().sheets[o.sheetIndex], setup = sheet.pageSetup ?? {}, number = pageNumber(o, page), value = pageHeaderFooter(setup, page.number, number)[kind], rect = page[kind], band2 = o.doc.createElement("div");
  band2.className = `xpl-band xpl-${kind}`, band2.dataset.kind = kind, band2.style.cssText = `left:${rect.x - page.paper.x}px;top:${rect.y - page.paper.y}px;width:${rect.width}px;min-height:${Math.max(rect.height, 18)}px`;
  let size = 1056 / 72 * (setup.scaleWithDoc === false ? 1 : o.layout.scale);
  band2.style.fontSize = `${size}px`;
  let rendered = renderHeaderFooterRuns(value, {
    page: number,
    pages: o.layout.pages.length,
    sheet: sheet.name,
    file: o.fileName,
    date: o.date,
    locale: o.ctx.locale(),
    themeColors: o.ctx.workbook().theme.colors
  }), empty = !value;
  for (let section of SECTIONS) {
    let cell = o.doc.createElement("span");
    cell.className = "xpl-section", cell.dataset.section = section, cell.style.textAlign = section;
    let runs = rendered.sections[section];
    for (let run of runs) {
      if (run.picture) {
        let workbook = o.ctx.workbook(), image = headerFooterPicture(sheet, kind, section, page.number, number), url = image ? headerFooterImageUrl(workbook, image) : void 0;
        if (image && url) {
          let img = o.doc.createElement("img"), { width, height } = headerFooterImageSize(
            image,
            setup.scaleWithDoc === false ? 1 : o.layout.scale
          );
          img.src = url, img.alt = "", img.style.cssText = `width:${width}px;height:${height}px;vertical-align:top`, cell.append(img);
        }
        continue;
      }
      let span = o.doc.createElement("span");
      span.textContent = run.text;
      let { style: style2 } = run;
      style2.font && (span.style.fontFamily = workbookFontFamily(style2.font)), style2.size && (span.style.fontSize = `${style2.size / 11 * size}px`), style2.color && (span.style.color = style2.color), style2.bold && (span.style.fontWeight = "700"), style2.italic && (span.style.fontStyle = "italic");
      let lines = [
        (style2.underline || style2.doubleUnderline) && "underline",
        style2.strike && "line-through"
      ].filter(Boolean);
      lines.length && (span.style.textDecoration = lines.join(" ")), style2.doubleUnderline && (span.style.textDecorationStyle = "double"), (style2.superscript || style2.subscript) && (span.style.verticalAlign = style2.superscript ? "super" : "sub", span.style.fontSize = `${(style2.size ?? 11) / 11 * size * 0.7}px`), cell.append(span);
    }
    empty && section === "center" && (cell.classList.add("xpl-placeholder"), cell.textContent = o.ctx.t(kind === "header" ? "Add header" : "Add footer")), band2.append(cell);
  }
  return band2;
}
function editBand(o, page, band2, kind, section, done) {
  let session = o.ctx.session(), sheet = o.ctx.workbook()?.sheets[o.sheetIndex];
  if (!session || !sheet || o.ctx.readOnly()) return;
  let setup = sheet.pageSetup ?? {}, key = headerFooterKey(setup, kind, page.number, pageNumber(o, page)), current = splitHeaderFooter(setup[key] ?? "");
  band2.classList.add("xpl-editing"), band2.replaceChildren();
  let inputs = {};
  for (let name of SECTIONS) {
    let input = o.doc.createElement("input");
    input.type = "text", input.className = "xpl-band-input", input.value = current[name], input.spellcheck = false, input.dataset.section = name, input.setAttribute("aria-label", o.ctx.t(SECTION_LABELS[name])), input.title = o.ctx.t("Codes: &P page, &N pages, &D date, &T time, &F file, &A sheet"), band2.append(input), inputs[name] = input;
  }
  let finished = false, finish = (save) => {
    if (!finished) {
      if (finished = true, save) {
        let text3 = composeHeaderFooter({
          left: inputs.left.value,
          center: inputs.center.value,
          right: inputs.right.value
        });
        text3 !== (setup[key] ?? "") && session.setPageSetup(o.sheetIndex, { [key]: text3 || void 0 });
      }
      done();
    }
  };
  band2.addEventListener("focusout", (event) => {
    let next = event.relatedTarget;
    (!next || !band2.contains(next)) && finish(true);
  }), band2.addEventListener("keydown", (event) => {
    event.key === "Enter" ? (event.preventDefault(), finish(true)) : event.key === "Escape" && (event.preventDefault(), finish(false)), event.stopPropagation();
  }), inputs[section].focus(), inputs[section].select();
}

// src/xlsx/page-views/page-layout-css.ts
var PAGE_LAYOUT_CSS = `
.xve-grid-host[data-view="pageLayout"]>.xg-root{display:none}
.xpl-root{position:absolute;inset:0;overflow:auto;background:var(--xve-page-surround, var(--office-surface, #e6e6e6));
	font-family:var(--xve-font,var(--office-font,system-ui,sans-serif));outline:none;color:#000;-webkit-user-select:none;user-select:none}
.xpl-root[hidden]{display:none}
.xpl-sizer{display:grid;grid-template-columns:20px 1fr;grid-template-rows:20px 1fr;position:relative}
.xpl-corner{position:sticky;left:0;top:0;z-index:7;background:var(--xve-header-bg, var(--office-surface, #f3f3f3));border-right:1px solid var(--xve-border,var(--office-border,#c6c6c6));border-bottom:1px solid var(--xve-border,var(--office-border,#c6c6c6))}
.xpl-ruler-h{position:sticky;top:0;z-index:6;height:20px;background:var(--xve-header-bg, var(--office-surface, #f3f3f3));overflow:hidden;border-bottom:1px solid var(--xve-border,var(--office-border,#c6c6c6))}
.xpl-ruler-v{position:sticky;left:0;z-index:6;width:20px;background:var(--xve-header-bg, var(--office-surface, #f3f3f3));overflow:hidden;border-right:1px solid var(--xve-border,var(--office-border,#c6c6c6))}
.xpl-ruler-area{position:absolute;background:var(--office-background,#fff)}
.xpl-ruler-margin{position:absolute;background:var(--office-selected,#c8c8c8)}
.xpl-ruler-h .xpl-ruler-area,.xpl-ruler-h .xpl-ruler-margin{top:0;bottom:0}
.xpl-ruler-v .xpl-ruler-area,.xpl-ruler-v .xpl-ruler-margin{left:0;right:0}
.xpl-tick{position:absolute;background:var(--office-muted-foreground,#767676)}
.xpl-ruler-h .xpl-tick{bottom:0;width:1px}
.xpl-ruler-v .xpl-tick{right:0;height:1px}
.xpl-ruler-num{position:absolute;font-size:var(--office-font-size-2xs,10px);line-height:1;color:var(--office-foreground,#444)}
.xpl-ruler-v .xpl-ruler-num{left:2px}
.xpl-canvas{position:relative;overflow:hidden}
.xpl-scaled{position:absolute;left:0;top:0;transform-origin:0 0}
.xpl-page{position:absolute;box-sizing:border-box;background:#fff;box-shadow:0 1px 5px rgba(0,0,0,.3)}
.xpl-content{position:absolute;overflow:hidden}
.xpl-inner{position:absolute;left:0;top:0;transform-origin:0 0;font-family:"Calibri","Carlito",sans-serif}
.xpl-inner table{border-collapse:collapse;table-layout:fixed}
.xpl-inner td{overflow:hidden;padding:0 3px;box-sizing:border-box;line-height:1.2}
.xpl-colhdr,.xpl-rowhdr{position:absolute;box-sizing:border-box;display:flex;align-items:center;justify-content:center;
	font-size:var(--office-font-size-xs,11px);color:var(--xve-header-fg, var(--office-foreground, #444));background:var(--xve-header-bg, var(--office-surface, #f3f3f3));border:1px solid var(--xve-header-line, var(--office-border, #d4d4d4));overflow:hidden}
.xpl-blank{position:absolute;inset:0;pointer-events:none;z-index:1;display:flex;align-items:center;justify-content:center;color:#767676;font-size:14px;cursor:cell}
.xpl-band{position:absolute;display:flex;line-height:1.2;box-sizing:border-box;cursor:text}
.xpl-section{flex:1 1 0;min-width:0;white-space:pre-wrap;overflow:hidden;padding:0 2px;border:1px solid transparent}
.xpl-band:hover .xpl-section{border-color:#bbb;border-style:dashed}
.xpl-placeholder{color:#8a8a8a;text-align:center!important}
.xpl-band.xpl-editing{background:#fff;z-index:4;box-shadow:0 0 0 1px #217346}
.xpl-band-input{flex:1 1 0;min-width:0;box-sizing:border-box;font:inherit;font-size:13px;border:1px solid #bbb;padding:1px 3px;margin:0}
.xpl-sel{position:absolute;left:0;top:0;pointer-events:none;z-index:3}
.xpl-shade{position:absolute;background:var(--xve-selection, color-mix(in srgb, var(--office-accent, #217346) 12%, transparent))}
.xpl-active{position:absolute;box-sizing:border-box;border:2px solid var(--xve-selection-border, var(--office-accent, #217346))}
.xpl-ants{position:absolute;box-sizing:border-box;--a:var(--xve-selection-border, var(--office-accent, #217346));
	background-image:linear-gradient(90deg,var(--a) 50%,transparent 50%),linear-gradient(90deg,var(--a) 50%,transparent 50%),linear-gradient(0deg,var(--a) 50%,transparent 50%),linear-gradient(0deg,var(--a) 50%,transparent 50%);
	background-repeat:repeat-x,repeat-x,repeat-y,repeat-y;background-size:8px 2px,8px 2px,2px 8px,2px 8px;
	background-position:0 0,0 100%,0 0,100% 0;animation:xpl-ants .5s linear infinite}
@keyframes xpl-ants{to{background-position:8px 0,-8px 100%,0 -8px,100% 8px}}
@media (prefers-reduced-motion:reduce){.xpl-ants{animation:none}}
.xpl-edit{position:absolute;box-sizing:border-box;z-index:5;border:2px solid var(--xve-selection-border, var(--office-accent, #217346));
	background:#fff;font-family:"Calibri","Carlito",sans-serif;padding:0 3px;margin:0;outline:none}
.xpl-error{padding:24px;color:#a4262c}
`;
var EIGHTH = 96 / 8;
function rule(doc, host, axis, origin, margin, marginEnd, paper, z) {
  let span = (from, length, cls) => {
    let node = doc.createElement("div");
    node.className = cls, node.style.cssText = axis === "h" ? `left:${from}px;width:${length}px` : `top:${from}px;height:${length}px`, host.append(node);
  };
  span(origin, paper * z, "xpl-ruler-area"), span(origin, margin * z, "xpl-ruler-margin"), span(origin + (paper - marginEnd) * z, marginEnd * z, "xpl-ruler-margin");
  let eighths = Math.floor(paper / EIGHTH);
  for (let i = 0; i <= eighths; i++) {
    let at = i * EIGHTH, offset = at - margin, whole = Math.abs(offset) < 0.01 || Math.abs(offset / 96 - Math.round(offset / 96)) < 1e-3, half = !whole && Math.abs(offset / 48 - Math.round(offset / 48)) < 1e-3, tick = doc.createElement("div");
    tick.className = "xpl-tick";
    let size = whole ? 9 : half ? 6 : 3, pos = origin + at * z;
    if (tick.style.cssText = axis === "h" ? `left:${pos}px;height:${size}px` : `top:${pos}px;width:${size}px`, host.append(tick), whole && Math.abs(offset) > 0.01) {
      let label = doc.createElement("span");
      label.className = "xpl-ruler-num", label.textContent = String(Math.abs(Math.round(offset / 96))), label.style.cssText = axis === "h" ? `left:${pos + 2}px;top:2px` : `top:${pos + 2}px`, host.append(label);
    }
  }
}
function paintRulers(doc, horizontal, vertical, layout, z, pad) {
  horizontal.replaceChildren(), vertical.replaceChildren();
  let { margins, paperWidth, paperHeight } = layout.plan, cols = Math.max(...layout.pages.map((p) => p.slotCol)) + 1, rows = Math.min(50, Math.max(...layout.pages.map((p) => p.slotRow)) + 1), gap = PAGE_VIEW_GAP;
  for (let c = 0; c < Math.min(cols, 20); c++)
    rule(
      doc,
      horizontal,
      "h",
      (pad + c * (paperWidth + gap)) * z,
      margins.left * 96,
      margins.right * 96,
      paperWidth,
      z
    );
  for (let r = 0; r < rows; r++)
    rule(
      doc,
      vertical,
      "v",
      (pad + r * (paperHeight + gap)) * z,
      margins.top * 96,
      margins.bottom * 96,
      paperHeight,
      z
    );
}
function createPageEditor(o) {
  let input, endCurrent, close = () => {
    let node = input;
    input = void 0, node?.remove();
  }, commit = (row2, col, text3, next, r1c1) => {
    let session = o.ctx.session(), sheetIndex = o.ctx.activeSheet();
    if (close(), session)
      try {
        let previous = cellInputText(session.workbook, sheetIndex, row2, col), corrected = correctCellInput(text3, previous, excelProofing(o.ctx), {
          date1904: session.workbook.date1904
        }), input2 = r1c1 && isFormulaText(corrected) ? formulaFromR1C1(corrected, { row: row2, col }) : corrected;
        session.setCellInput(sheetIndex, row2, col, input2);
      } catch (error) {
        o.ctx.toast(error instanceof Error ? error.message : String(error), "error");
      }
    if (next !== "none") {
      let sheet = o.ctx.workbook()?.sheets[sheetIndex];
      o.ctx.selection.set(
        selectCell(sheetIndex, sheet, {
          row: row2 + (next === "down" ? 1 : 0),
          col: col + (next === "right" ? 1 : 0)
        })
      );
    }
    o.done();
  };
  return {
    get editing() {
      return input !== void 0;
    },
    rectFor: (at) => o.rectOf(at.row, at.col),
    begin(row2, col, text3) {
      if (o.ctx.readOnly() || !o.ctx.session()) return;
      let rect = o.rectOf(row2, col);
      if (!rect) return;
      endCurrent?.("none", false);
      let node = o.doc.createElement("input"), r1c1 = o.ctx.workbook()?.refMode === "R1C1";
      node.className = "xpl-edit", node.type = "text", node.value = text3;
      let spelling = () => updateCellSpellcheck(node, o.ctx, true);
      spelling(), node.addEventListener("input", spelling), node.setAttribute("aria-label", o.ctx.t("Edit cell")), node.style.cssText = `left:${rect.x}px;top:${rect.y}px;min-width:${rect.width}px;width:${Math.max(rect.width, 80)}px;height:${rect.height}px;font-size:${14.67 * o.scale()}px`;
      let finished = false, end = (next, save) => {
        finished || (finished = true, endCurrent = void 0, save ? commit(row2, col, node.value, next, r1c1) : (close(), o.done()));
      };
      node.addEventListener("keydown", (event) => {
        event.stopPropagation(), event.key === "Enter" ? (event.preventDefault(), end("down", true)) : event.key === "Tab" ? (event.preventDefault(), end("right", true)) : event.key === "Escape" && (event.preventDefault(), end("none", false));
      }), node.addEventListener("blur", () => end("none", true)), input = node, endCurrent = end, o.scaled.append(node), node.focus(), node.setSelectionRange(node.value.length, node.value.length);
    },
    cancel() {
      endCurrent?.("none", false);
    }
  };
}

// src/xlsx/page-views/page-layout-view.ts
var PAD = 24, el3 = (doc, tag, cls) => {
  let node = doc.createElement(tag);
  return node.className = cls, node;
}, css = (node, rect, origin = { x: 0, y: 0 }) => {
  node.style.cssText += `;left:${rect.x - origin.x}px;top:${rect.y - origin.y}px;width:${rect.width}px;height:${rect.height}px`;
};
function createPageLayoutView(ctx, host, fileName) {
  let doc = host.ownerDocument;
  if (!ctx.root.querySelector("style[data-xpl]")) {
    let style2 = doc.createElement("style");
    style2.dataset.xpl = "", style2.textContent = PAGE_LAYOUT_CSS, ctx.root.append(style2);
  }
  let root = el3(doc, "div", "xpl-root");
  root.tabIndex = 0, root.hidden = true, root.setAttribute("part", "page-layout"), root.setAttribute("role", "application"), root.setAttribute("aria-label", ctx.t("Page Layout view"));
  let sizer = el3(doc, "div", "xpl-sizer"), corner = el3(doc, "div", "xpl-corner"), rulerH = el3(doc, "div", "xpl-ruler-h"), rulerV = el3(doc, "div", "xpl-ruler-v"), canvas = el3(doc, "div", "xpl-canvas"), scaled = el3(doc, "div", "xpl-scaled"), selection = el3(doc, "div", "xpl-sel");
  canvas.append(scaled), sizer.append(corner, rulerH, rulerV, canvas), root.append(sizer), host.append(root);
  let active2 = false, layout, metrics, bandEditing = false, dragFrom, frame = 0, renderedKey = "", filled = /* @__PURE__ */ new Set(), pageNodes = /* @__PURE__ */ new Map(), zoom = () => {
    let user = ctx.grid()?.zoom() ?? ctx.workbook()?.sheets[ctx.activeSheet()]?.view.zoom ?? 100;
    if (user !== 100) return Math.max(0.1, user / 100);
    let available = root.clientWidth - 20;
    return available <= 0 ? 1 : Math.max(0.1, Math.min(1, available / ((layout?.plan.paperWidth ?? 816) + PAD * 2)));
  }, sheetIndex = () => ctx.activeSheet(), clipboard = createPageLayoutClipboard({
    ctx,
    root,
    busy: () => editor.editing || bandEditing,
    repaint: () => active2 && !frame && paintSelection()
  }), bandOptions = () => layout && ctx.workbook() ? { ctx, doc, layout, sheetIndex: sheetIndex(), fileName: fileName(), date: /* @__PURE__ */ new Date() } : void 0, fillPage = (page) => {
    let node = pageNodes.get(page.number), workbook = ctx.workbook();
    if (!node || !workbook || !layout || filled.has(page.number)) return;
    filled.add(page.number);
    let sheet = workbook.sheets[sheetIndex()], content = node.querySelector(".xpl-content");
    if (page.blank) {
      let blank = el3(doc, "div", "xpl-blank");
      blank.textContent = ctx.t("Click to add data"), content.append(blank);
    }
    let inner = el3(doc, "div", "xpl-inner");
    inner.style.transform = `scale(${layout.scale})`, inner.innerHTML = pageTable(
      workbook,
      sheetIndex(),
      {
        rows: page.rows,
        columns: page.columns,
        width: page.colLefts.length ? page.colLefts[page.colLefts.length - 1] + metrics.colWidth(page.columns[page.columns.length - 1]) : 0
      },
      { headings: false, gridLines: sheet.view.showGridLines !== false }
    ), content.append(inner);
  }, fillVisible = () => {
    if (!active2 || !layout) return;
    let z = zoom(), top = root.scrollTop / z - PAD, bottom = (root.scrollTop + root.clientHeight) / z;
    for (let page of layout.pages)
      page.paper.y + page.paper.height > top - 600 && page.paper.y < bottom + 600 && fillPage(page);
  }, headings = (page, node) => {
    let workbook = ctx.workbook(), sheet = workbook?.sheets[sheetIndex()];
    !layout || !metrics || sheet?.view.showHeaders === false || (page.columns.forEach((col, i) => {
      let cell = el3(doc, "div", "xpl-colhdr");
      cell.textContent = workbook?.refMode === "R1C1" ? String(col + 1) : columnLabel(col), cell.style.cssText = `left:${page.content.x - page.paper.x + page.colLefts[i] * layout.scale}px;top:${page.content.y - page.paper.y - 17}px;width:${metrics.colWidth(col) * layout.scale}px;height:16px`, node.append(cell);
    }), page.rows.forEach((row2, i) => {
      let cell = el3(doc, "div", "xpl-rowhdr");
      cell.textContent = String(row2 + 1), cell.style.cssText = `left:${page.content.x - page.paper.x - 34}px;top:${page.content.y - page.paper.y + page.rowTops[i] * layout.scale}px;width:32px;height:${metrics.rowHeight(row2) * layout.scale}px`, node.append(cell);
    }));
  }, render = () => {
    if (frame = 0, !active2) return;
    let workbook = ctx.workbook();
    if (scaled.replaceChildren(), pageNodes.clear(), filled.clear(), layout = void 0, !workbook || !workbook.sheets[sheetIndex()]) return;
    try {
      layout = pageViewLayout(workbook, sheetIndex());
    } catch (error) {
      let message = el3(doc, "div", "xpl-error");
      message.textContent = ctx.t(
        error instanceof Error ? error.message : "Page Layout view is not available."
      ), scaled.append(message);
      return;
    }
    metrics = createGridMetrics(workbook.sheets[sheetIndex()], { zoom: 100 });
    let z = zoom();
    renderedKey = `${z}|${ctx.locale()}`;
    let width = (layout.width + PAD * 2) * z, height = (layout.height + PAD * 2) * z;
    canvas.style.cssText = `width:${width}px;height:${height}px`, scaled.style.cssText = `width:${layout.width + PAD * 2}px;height:${layout.height + PAD * 2}px;transform:scale(${z})`, paintRulers(doc, rulerH, rulerV, layout, z, PAD);
    let bands = bandOptions();
    for (let page of layout.pages) {
      let node = el3(doc, "div", "xpl-page");
      node.dataset.page = String(page.number), css(node, { ...page.paper, x: page.paper.x + PAD, y: page.paper.y + PAD }), node.append(renderBand(bands, page, "header"), renderBand(bands, page, "footer"));
      let content = el3(doc, "div", "xpl-content");
      css(content, page.content, page.paper), node.append(content), headings(page, node), scaled.append(node), pageNodes.set(page.number, node);
    }
    if (selection.style.cssText = `left:${PAD}px;top:${PAD}px`, scaled.append(selection), fillVisible(), paintSelection(), !bandEditing && takeHeaderEditRequest(ctx)) {
      let { row: row2, col } = ctx.selection.get().active, number = pageOfCell(layout, row2, col), page = layout.pages.find((page2) => page2.number === number) ?? layout.pages[0];
      page && openBand(page, "header", "center");
    }
  }, schedule = () => {
    frame || (frame = (doc.defaultView ?? window).requestAnimationFrame(render));
  }, toCanvas = (clientX, clientY) => {
    let rect = scaled.getBoundingClientRect(), z = zoom();
    return { x: (clientX - rect.left) / z - PAD, y: (clientY - rect.top) / z - PAD };
  }, editor = createPageEditor({
    ctx,
    doc,
    scaled,
    rectOf: (row2, col) => {
      if (!layout || !metrics) return;
      let n = pageOfCell(layout, row2, col), rect = n === void 0 ? void 0 : pageViewCellRect(layout, metrics, n, row2, col);
      return rect && { ...rect, x: rect.x + PAD, y: rect.y + PAD };
    },
    scale: () => layout?.scale ?? 1,
    done: () => root.focus({ preventScroll: true })
  });
  function paintSelection() {
    selection.replaceChildren();
    let sel = ctx.selection.get();
    if (!layout || !metrics || sel.sheet !== sheetIndex()) return;
    for (let range2 of sel.ranges)
      for (let rect2 of pageRects(layout, metrics, range2)) {
        let shade = el3(doc, "div", "xpl-shade");
        css(shade, rect2), selection.append(shade);
      }
    let at = sel.active, n = pageOfCell(layout, at.row, at.col), rect = n === void 0 ? void 0 : pageViewCellRect(layout, metrics, n, at.row, at.col);
    if (rect) {
      let box = el3(doc, "div", "xpl-active");
      css(box, rect), selection.append(box);
    }
    let ants = clipboard.marquee();
    if (ants)
      for (let rect2 of pageRects(layout, metrics, ants.range)) {
        let box = el3(doc, "div", "xpl-ants");
        css(box, rect2), selection.append(box);
      }
  }
  let select2 = (row2, col, extend) => {
    let sheet = ctx.workbook()?.sheets[sheetIndex()], current = ctx.selection.get();
    ctx.selection.set(
      extend && current.sheet === sheetIndex() ? extendSelection(current, sheet, { row: row2, col }) : selectCell(sheetIndex(), sheet, { row: row2, col })
    );
  }, openBand = (page, kind, section) => {
    let o = bandOptions(), node = pageNodes.get(page.number)?.querySelector(`.xpl-${kind}`);
    !o || !node || ctx.readOnly() || (bandEditing = true, editBand(o, page, node, kind, section, () => {
      bandEditing = false, render(), root.focus({ preventScroll: true });
    }));
  };
  root.addEventListener("pointerdown", (event) => {
    if (event.button !== 0 || !layout || !metrics || editor.editing || event.target.closest(".xpl-ruler-h,.xpl-ruler-v,.xpl-corner") || bandEditing) return;
    let { x, y } = toCanvas(event.clientX, event.clientY), hit = pageViewHit(layout, metrics, x, y);
    if (!hit) return;
    let page = layout.pages.find((p) => p.number === hit.page);
    hit.kind === "header" || hit.kind === "footer" ? (event.preventDefault(), openBand(page, hit.kind, hit.section)) : hit.kind === "cell" ? (root.focus({ preventScroll: true }), event.preventDefault(), select2(hit.row, hit.col, event.shiftKey), dragFrom = { row: hit.row, col: hit.col }) : hit.kind === "blank" && (event.preventDefault(), select2(0, 0, false), editor.begin(0, 0, ""));
  }), root.addEventListener("pointermove", (event) => {
    if (!dragFrom || !layout || !metrics || event.buttons !== 1) return;
    let { x, y } = toCanvas(event.clientX, event.clientY), hit = pageViewHit(layout, metrics, x, y);
    if (hit?.kind === "cell") {
      let sheet = ctx.workbook()?.sheets[sheetIndex()], base = selectCell(sheetIndex(), sheet, dragFrom);
      ctx.selection.set(extendSelection(base, sheet, { row: hit.row, col: hit.col }));
    }
  });
  let release = () => dragFrom = void 0;
  root.addEventListener("pointerup", release), root.addEventListener("pointercancel", release), root.addEventListener("dblclick", (event) => {
    if (!layout || !metrics || editor.editing) return;
    let { x, y } = toCanvas(event.clientX, event.clientY), hit = pageViewHit(layout, metrics, x, y), workbook = ctx.workbook();
    hit?.kind === "cell" && workbook && editor.begin(hit.row, hit.col, cellInputText(workbook, sheetIndex(), hit.row, hit.col));
  }), root.addEventListener("scroll", () => fillVisible(), { passive: true });
  let resize2 = typeof ResizeObserver > "u" ? void 0 : new ResizeObserver(
    () => active2 && renderedKey !== `${zoom()}|${ctx.locale()}` && schedule()
  );
  resize2?.observe(root), root.addEventListener("keydown", (event) => {
    if (editor.editing || bandEditing || event.target !== root || clipboard.handleKey(event)) return;
    let sel = ctx.selection.get(), at = sel.active, workbook = ctx.workbook(), move = (dr, dc) => {
      event.preventDefault(), select2(Math.max(0, at.row + dr), Math.max(0, at.col + dc), event.shiftKey);
      let rect = editor.rectFor(ctx.selection.get().active);
      rect && root.scrollTo({ top: Math.max(0, (rect.y - 120) * zoom() - 40) });
    };
    if (event.key === "ArrowDown") move(1, 0);
    else if (event.key === "ArrowUp") move(-1, 0);
    else if (event.key === "ArrowLeft") move(0, -1);
    else if (event.key === "ArrowRight") move(0, 1);
    else if (event.key === "F2" || event.key === "Enter")
      event.preventDefault(), workbook && editor.begin(at.row, at.col, cellInputText(workbook, sheetIndex(), at.row, at.col));
    else if (event.key === "Delete" || event.key === "Backspace") {
      event.preventDefault();
      let session = ctx.session();
      session && !ctx.readOnly() && session.batch("Clear contents", () => {
        for (let range2 of sel.ranges)
          for (let r = range2.start.row; r <= range2.end.row; r++)
            for (let c = range2.start.col; c <= range2.end.col; c++)
              session.setCellInput(sheetIndex(), r, c, "");
      });
    } else event.key.length === 1 && !event.ctrlKey && !event.metaKey && !event.altKey && (event.preventDefault(), editor.begin(at.row, at.col, event.key));
  });
  let offSelection = ctx.selection.onChange(() => active2 && !frame && paintSelection()), offModel = ctx.onModelChange(() => active2 && !editor.editing && !bandEditing && schedule());
  return {
    element: root,
    refresh() {
      active2 && !bandEditing && (hasHeaderEditRequest(ctx) || renderedKey !== `${zoom()}|${ctx.locale()}`) && schedule();
    },
    setActive(on) {
      active2 !== on && (active2 = on, root.hidden = !on, on ? (clipboard.bind(), render()) : (editor.cancel(), scaled.replaceChildren()));
    },
    destroy() {
      offSelection(), clipboard.destroy(), resize2?.disconnect(), offModel(), root.remove();
    }
  };
}

// src/xlsx/page-views/index.ts
function mountPageViews(ctx, host, fileName) {
  let view = createPageLayoutView(ctx, host, fileName), shown3, sync = () => {
    let next = ctx.workbook()?.sheets[ctx.activeSheet()]?.view?.mode ?? "normal";
    if (next !== shown3) {
      let wasLayout = shown3 === "pageLayout";
      shown3 = next, host.dataset.view = next, view.setActive(next === "pageLayout"), wasLayout && next !== "pageLayout" && ctx.grid()?.focus();
    }
  }, off = ctx.onModelChange(sync);
  return sync(), {
    refresh() {
      sync(), view.refresh();
    },
    destroy() {
      off(), view.destroy();
    }
  };
}

// src/xlsx/ribbon/render-group.ts
var isSmall = (control) => control.kind === "button" || control.kind === "toggle" || control.kind === "split" || control.kind === "menu" ? control.size !== "large" : control.kind === "color" || control.kind === "select";
function layoutSmall(scope, run) {
  let { doc } = scope, render = (controls) => {
    let box = el2(doc, "div", "ribbon-stack");
    for (let control of controls) {
      let node = renderControl(scope, control, true);
      node && box.append(node);
    }
    return box;
  }, lines;
  if (run.some((control) => control.kind === "separator")) {
    lines = [[]];
    for (let control of run)
      control.kind === "separator" ? lines.push([]) : lines[lines.length - 1].push(control);
  } else if (run[0]?.kind === "select" && run.some((control) => control.kind !== "select")) {
    let lead = run.findIndex((control) => control.kind !== "select");
    lines = [run.slice(0, lead), run.slice(lead)];
  }
  if (lines) {
    let column = el2(doc, "div", "ribbon-stack");
    for (let line of lines.filter((items2) => items2.length)) {
      let row2 = render(line);
      row2.childElementCount && column.append(row2);
    }
    return column.childElementCount ? [column] : [];
  }
  let columns = [];
  for (let at = 0; at < run.length; at += 3) {
    let box = render(run.slice(at, at + 3));
    box.childElementCount && columns.push(box);
  }
  return columns;
}
function renderGroup(scope, group) {
  let { ctx, doc } = scope, node = el2(doc, "div", "ribbon-group"), caption = ctx.t(group.label);
  node.dataset.group = group.id, node.dataset.label = group.label, node.dataset.caption = caption, node.setAttribute("role", "group"), node.setAttribute("aria-label", caption);
  let run = [], flush = () => {
    node.append(...layoutSmall(scope, run)), run = [];
  };
  for (let control of group.controls) {
    if (isSmall(control) || control.kind === "separator") {
      run.push(control);
      continue;
    }
    flush();
    let rendered = renderControl(scope, control, false);
    rendered && node.append(rendered);
  }
  flush();
  let launcher = group.launcher ? ctx.commands.get(group.launcher) : void 0;
  if (launcher) {
    let button5 = commandButton(scope, launcher, { size: "small" });
    button5.className = "ribbon-launcher", button5.replaceChildren(ribbonIcon(doc, "launcher", 10)), button5.dataset.launcher = "", node.append(button5);
  }
  return node.childElementCount ? node : null;
}
var TAB_KEYS = {
  home: "H",
  insert: "N",
  draw: "JI",
  "page-layout": "P",
  pageLayout: "P",
  formulas: "M",
  data: "A",
  review: "R",
  view: "W",
  help: "Y",
  "table-design": "JT",
  tableDesign: "JT",
  "chart-design": "JC",
  chartDesign: "JC",
  "chart-format": "JO",
  chartFormat: "JO"
}, COMMAND_KEYS = {
  Paste: "V",
  Cut: "X",
  Copy: "C",
  "Format Painter": "FP",
  Font: "FF",
  "Font Size": "FS",
  "Increase Font Size": "FG",
  "Decrease Font Size": "FK",
  Bold: "1",
  Italic: "2",
  Underline: "3",
  Borders: "B",
  "Fill Color": "H",
  "Font Color": "FC",
  "Top Align": "AT",
  "Middle Align": "AM",
  "Bottom Align": "AB",
  "Align Left": "AL",
  Center: "AC",
  "Align Right": "AR",
  "Wrap Text": "W",
  "Merge & Center": "M",
  "Number Format": "N",
  "Accounting Number Format": "AN",
  "Percent Style": "P",
  "Comma Style": "K",
  "Increase Decimal": "0",
  "Decrease Decimal": "9",
  "Conditional Formatting": "L",
  "Format as Table": "T",
  "Cell Styles": "J",
  Insert: "I",
  Delete: "D",
  Format: "O",
  AutoSum: "U",
  Fill: "FI",
  Clear: "E",
  "Sort & Filter": "S",
  "Find & Select": "FD"
}, labelOf = (node) => node.dataset.labelKey ?? node.getAttribute("aria-label") ?? "";
function collectKeyTips(panel3) {
  let targets = [], seen = /* @__PURE__ */ new Set();
  for (let control of panel3.querySelectorAll(
    "button[data-command]:not([data-launcher]), select[data-command], input[data-command], .ribbon-menu-button, .ribbon-overflow-button"
  )) {
    if (seen.has(control) || !control.getClientRects().length || control.closest("[data-xve-hidden]"))
      continue;
    seen.add(control);
    let activate = () => {
      if (control instanceof HTMLSelectElement || control instanceof HTMLInputElement) {
        control.focus();
        try {
          control instanceof HTMLSelectElement && control.showPicker?.();
        } catch {
        }
      } else control.click();
    };
    targets.push({ key: COMMAND_KEYS[labelOf(control)] ?? "", element: control, activate });
  }
  return assignKeyTips(targets, (target52) => target52.element.getAttribute("aria-label") ?? ""), targets;
}
var runTips = (root, targets, onDone) => (
  // Fixed badges sit in the light DOM, so the tabs inside the ribbon's shadow root need no styles.
  runKeyTips(root, targets, onDone, "xve-keytip xve-keytip-command")
), active;
function showTabKeyTips(root, select2) {
  active?.();
  let file = root.fileButton(), targets = file ? [{ key: "F", element: file, activate: () => file.click() }] : [];
  for (let panel3 of [...root.children].filter(
    (node) => node.classList.contains("ribbon-panel")
  )) {
    let id = panel3.dataset.tab ?? "", tab = tabButton(root, id);
    if (!tab || isTabHidden(panel3)) continue;
    let used = targets.map((target52) => target52.key), key = TAB_KEYS[id] ?? "";
    (!key || used.includes(key)) && (key = [...(tab.textContent ?? id).toUpperCase().replace(/[^A-Z]/g, "")].find(
      (ch) => !used.includes(ch)
    ) ?? `Z${used.length}`), targets.push({
      key,
      element: tab,
      activate: () => {
        select2(id), tab.focus(), active = runTips(root, collectKeyTips(panel3), () => active = void 0);
      }
    });
  }
  active = runTips(root, targets, () => active = void 0);
}
function hideKeyTips() {
  active?.();
}
var HIDDEN = "data-xve-hidden", CONTROLS = "[data-command], .ribbon-menu-button", RibbonVisibilityCache = class {
  #root;
  #controls = [];
  #stacks = [];
  #groups = [];
  #panels = [];
  #dirty = true;
  constructor(root) {
    this.#root = root;
  }
  invalidate() {
    this.#dirty = true;
  }
  #collect() {
    let root = this.#root;
    this.#controls = [];
    for (let control of root.querySelectorAll(`.ribbon-panel ${CONTROLS}`)) {
      let id = control.dataset.command, menu2 = control.dataset.menuCommands?.split(" ").filter(Boolean), rawHolder = control.closest(".ribbon-labelled-select") ?? control.closest(".ribbon-split, .ribbon-combo"), holder = rawHolder && rawHolder.querySelector("[data-command]") === control ? rawHolder : void 0;
      this.#controls.push({ control, id, menu: menu2, holder, hidden: void 0 });
    }
    let nonLaunchers = (node) => [...node.querySelectorAll(CONTROLS)].filter(
      (control) => !control.hasAttribute("data-launcher")
    );
    this.#stacks = [...root.querySelectorAll(".ribbon-stack")].map((node) => ({
      node,
      controls: nonLaunchers(node)
    })), this.#groups = [...root.querySelectorAll(".ribbon-group")].map((node) => ({
      node,
      controls: nonLaunchers(node)
    })), this.#panels = [...root.children].filter((node) => node.classList.contains("ribbon-panel")).map((panel3) => ({
      tabId: panel3.dataset.tab ?? "",
      controls: nonLaunchers(panel3)
    })), this.#dirty = false;
  }
  apply(isHidden) {
    let rebuilt = this.#dirty;
    rebuilt && this.#collect();
    let changed = rebuilt;
    for (let i = 0; i < this.#controls.length; i++) {
      let entry = this.#controls[i], hide = entry.id ? isHidden(entry.id) : !!(entry.menu?.length && entry.menu.every(isHidden));
      entry.hidden !== hide && (entry.hidden = hide, changed = true, entry.control.toggleAttribute(HIDDEN, hide), entry.holder?.toggleAttribute(HIDDEN, hide));
    }
    if (!changed) return;
    let empty = (controls) => controls.length > 0 && controls.every((control) => control.closest(`[${HIDDEN}]`) !== null);
    for (let i = 0; i < this.#stacks.length; i++) {
      let stack2 = this.#stacks[i];
      stack2.node.toggleAttribute(HIDDEN, empty(stack2.controls));
    }
    for (let i = 0; i < this.#groups.length; i++) {
      let group = this.#groups[i];
      group.node.toggleAttribute(HIDDEN, empty(group.controls));
    }
    for (let i = 0; i < this.#panels.length; i++) {
      let panel3 = this.#panels[i];
      setTabHidden(this.#root, panel3.tabId, "custom", empty(panel3.controls));
    }
  }
};

// src/xlsx/ribbon/ribbon.ts
function createRibbon(ctx, handlers) {
  defineRibbon();
  let doc = ctx.host.ownerDocument, root = doc.createElement("office-ui-ribbon");
  root.addEventListener("pointerdown", (event) => {
    ctx.grid()?.isEditing() && event.composedPath().some((node) => node instanceof Element && node.matches('[role="tab"][data-tab="insert"]')) && event.preventDefault();
  }), root.className = "xve-ribbon", root.setAttribute("part", "ribbon"), root.setAttribute("role", "toolbar"), root.setAttribute("file-expanded", "false"), root.toggleAttribute("collapsible", true);
  let scope = { ctx, doc, updates: [], isHidden: handlers.isHidden }, deferred = /* @__PURE__ */ new Map(), panelMap = /* @__PURE__ */ new Map(), contextualState = /* @__PURE__ */ new Map(), visibility = new RibbonVisibilityCache(root), lastHiddenTabsKey, tabs2 = [], stopListening, stopOverflow = () => {
  }, stopGalleries = () => {
  }, addIns = [], syncAddIns = () => syncRibbonAddIns(root, addIns, { panelClass: "ribbon-panel" }), panels = () => [
    ...[...root.children].filter(
      (node) => node.classList.contains("ribbon-panel")
    )
  ], panelFor = (id) => panelMap.get(id) ?? panels().find((panel3) => panel3.dataset.tab === id), select2 = (id) => {
    let panel3 = panelFor(id);
    panel3 && !isTabHidden(panel3) && selectTab(root, id);
  }, refit = () => {
    root.updateComplete.then(() => refitRibbon(root));
  };
  root.addEventListener("office-ribbon-select", () => {
    closeRibbonPopover(), refit();
  }), root.addEventListener("office-ribbon-collapse", refit), root.addEventListener("office-ribbon-file", () => handlers.openBackstage());
  let renderGroups = (panel3, tab, tabScope) => {
    for (let group of tab.groups) {
      let node = renderGroup(tabScope, group);
      node && panel3.append(node);
    }
  }, build = () => {
    unobserve(), closeRibbonPopover(), scope = { ctx, doc, updates: [], isHidden: handlers.isHidden }, deferred.clear(), panelMap.clear(), contextualState.clear(), visibility.invalidate(), lastHiddenTabsKey = void 0, tabs2 = [...ribbonTabs()], root.dataset.editorLocale = normalizeEditorLocale(ctx.locale()), root.setAttribute("aria-label", ctx.t("Ribbon")), root.setAttribute("label", ctx.t("Ribbon tabs")), root.setAttribute("file-label", ctx.t("File")), root.setAttribute("overflow-label", ""), root.setAttribute("collapse-label", ctx.t("Collapse the ribbon"));
    for (let panel3 of panels()) panel3.remove();
    for (let tab of tabs2) {
      let panel3 = el2(doc, "div", "ribbon-panel");
      panel3.id = `xve-panel-${tab.id}`, panel3.dataset.tab = tab.id, panel3.dataset.ribbonTab = tab.id, panel3.dataset.label = ctx.t(tab.label), tab.contextual && (panel3.dataset.contextual = ""), tab.deferControls || renderGroups(panel3, tab, scope), panelMap.set(tab.id, panel3), root.append(panel3);
    }
    syncAddIns(), refresh(), stopListening && observe();
  }, observe = () => {
    stopOverflow = attachRibbonOverflow(root), stopGalleries = wireCellStyleGalleries(root);
  }, unobserve = () => {
    stopOverflow(), stopGalleries(), stopOverflow = stopGalleries = () => {
    };
  }, hiddenTabsKey = (set) => {
    if (set.size === 0) return "";
    let key = "";
    for (let id of set) key += `${id}\0`;
    return key;
  }, applyHiddenTabs = (force = true) => {
    let next = handlers.hiddenTabs?.() ?? /* @__PURE__ */ new Set(), key = hiddenTabsKey(next);
    !force && key === lastHiddenTabsKey || (lastHiddenTabsKey = key, applyHostRibbonTabs(root, next));
  }, refresh = () => {
    for (let update2 of scope.updates) update2();
    let renderedDeferred = false;
    for (let tab of tabs2) {
      let show = true;
      try {
        show = tab.contextual ? tab.contextual(ctx) : !0;
      } catch {
        show = false;
      }
      if (show && tab.deferControls) {
        let panel3 = panelFor(tab.id);
        if (panel3) {
          let tabScope = deferred.get(panel3);
          tabScope || (tabScope = { ...scope, updates: [] }, renderGroups(panel3, tab, tabScope), deferred.set(panel3, tabScope), renderedDeferred = true);
          for (let update2 of tabScope.updates) update2();
        }
      }
      contextualState.get(tab.id) !== show && (contextualState.set(tab.id, show), setTabHidden(root, tab.id, "contextual", !show));
    }
    renderedDeferred && visibility.invalidate(), applyHiddenTabs(false), visibility.apply(handlers.isHidden);
  };
  return build(), {
    element: root,
    refresh,
    applyHiddenTabs: () => applyHiddenTabs(true),
    rebuild: build,
    selectTab: select2,
    setAddIns: (next) => {
      addIns = next;
      let before = root.querySelector("[data-add-in]");
      syncAddIns(), !(root.querySelector("[data-add-in]") === before || !stopListening) && (stopOverflow(), stopOverflow = attachRibbonOverflow(root));
    },
    activeTab: () => root.selected || void 0,
    showKeyTips: () => {
      root.focusTab(), showTabKeyTips(root, select2);
    },
    focus: () => root.focusTab(),
    connect: () => {
      if (stopListening) return;
      stopListening = onRibbonTabsChange(build);
      let current = ribbonTabs();
      current.length === tabs2.length && current.every((tab, index) => tab === tabs2[index]) ? observe() : build();
    },
    disconnect: () => {
      stopListening?.(), stopListening = void 0, unobserve(), closeRibbonPopover(ctx.host), closeRibbonOverflow(ctx.host);
    }
  };
}

// src/xlsx/ribbon-actions.ts
function createRibbonActions(ctx, handlers) {
  let doc = ctx.host.ownerDocument;
  defineRibbonActions(doc.defaultView?.customElements);
  let element = doc.createElement("office-ui-ribbon-actions");
  element.className = "xve-ribbon-actions", element.slot = "actions", element.addEventListener(
    "office-ribbon-mode",
    (event) => handlers.setReadOnly(event.detail.mode === "viewing")
  ), element.addEventListener("office-ribbon-comments", () => {
    ctx.commands.run("review.show-comments", element.control("comments"));
  }), element.addEventListener("office-ribbon-share", () => {
    ctx.commands.run("file.share");
  });
  let relocalize = () => {
    element.modeLabel = ctx.t("Editing mode"), element.modes = [
      { value: "editing", label: ctx.t("Editing") },
      { value: "viewing", label: ctx.t("Viewing") }
    ], element.commentsLabel = ctx.t("Comments"), element.commentsTitle = ctx.t("Show comments"), element.shareLabel = ctx.t("Share"), element.shareTitle = ctx.t("Share"), refresh();
  }, refresh = () => {
    element.mode = ctx.readOnly() ? "viewing" : "editing", element.noShare = !ctx.commands.get("file.share") || handlers.isHidden("file.share"), element.sharePressed = !!handlers.collaboration?.().active;
    let showComments = ctx.commands.get("review.show-comments");
    if (element.noComments = !showComments || handlers.isHidden("review.show-comments"), !showComments) return;
    let pressed = false;
    try {
      pressed = showComments.checked?.(ctx) ?? !1;
    } catch {
      pressed = false;
    }
    element.commentsPressed = pressed;
  };
  return relocalize(), { element, refresh, relocalize };
}
var hasWorkbook = (ctx) => !!ctx.workbook();
function adjacentSheet(ctx, step2) {
  let sheets = ctx.workbook()?.sheets ?? [];
  for (let at = ctx.activeSheet() + step2; at >= 0 && at < sheets.length; at += step2)
    if (sheets[at]?.state === "visible") return at;
}
function shellCommands(handlers) {
  let file = (id, label, command, icon16, shortcut) => ({
    id,
    label,
    icon: icon16,
    ...shortcut ? { shortcut } : {},
    enabled: (ctx) => command === "new" || command === "open" || hasWorkbook(ctx),
    run: () => handlers.fileCommand(command)
  });
  return [
    file("file.new", "New workbook", "new", "newFile", "Ctrl+N"),
    file("file.open", "Open", "open", "open", "Ctrl+O"),
    file("file.save", "Save", "save", "save", "Ctrl+S"),
    file("file.print", "Print", "print", "print", "Ctrl+P"),
    file("file.close", "Close", "close", "open"),
    file("file.export", "Save a copy as XLSX", "export", "export"),
    file("file.export-csv", "Export as CSV", "exportCsv", "export"),
    {
      id: "file.save-as",
      label: "Save As",
      icon: "copy",
      enabled: hasWorkbook,
      run: () => handlers.openBackstage("saveAs")
    },
    { id: "file.info", label: "Info", icon: "info", run: () => handlers.openBackstage("info") },
    {
      // The Protect Workbook card's action, so Tell me finds it as Excel's search does. Like
      // the other File commands it has no ribbon control, so Customize Ribbon does not list it;
      // `hiddenActions: ['file.encrypt']` and a hidden File tab hide it with the card.
      id: "file.encrypt",
      label: "Encrypt Workbook",
      icon: "lock",
      editing: true,
      enabled: hasWorkbook,
      run: () => handlers.encrypt()
    },
    {
      id: "file.share",
      label: "Share",
      icon: "share",
      // Announced as `file-command` first, so a host with its own sharing takes it over.
      run: () => handlers.fileCommand("share")
    },
    {
      id: "file.options",
      label: "Options",
      icon: "settings",
      run: () => handlers.openBackstage("options")
    },
    {
      id: "edit.undo",
      label: "Undo",
      icon: "undo",
      shortcut: "Ctrl+Z",
      editing: true,
      enabled: (ctx) => historyOf(ctx)?.canUndo() ?? false,
      run: (ctx) => {
        historyOf(ctx)?.undo();
      }
    },
    {
      id: "edit.redo",
      label: "Redo",
      icon: "redo",
      shortcut: "Ctrl+Y",
      editing: true,
      enabled: (ctx) => historyOf(ctx)?.canRedo() ?? false,
      run: (ctx) => {
        historyOf(ctx)?.redo();
      }
    },
    {
      id: "sheet.next",
      label: "Next sheet",
      shortcut: "Ctrl+PgDn",
      enabled: (ctx) => adjacentSheet(ctx, 1) !== void 0,
      run: (ctx) => {
        let next = adjacentSheet(ctx, 1);
        next !== void 0 && ctx.setActiveSheet(next);
      }
    },
    {
      id: "sheet.previous",
      label: "Previous sheet",
      shortcut: "Ctrl+PgUp",
      enabled: (ctx) => adjacentSheet(ctx, -1) !== void 0,
      run: (ctx) => {
        let previous = adjacentSheet(ctx, -1);
        previous !== void 0 && ctx.setActiveSheet(previous);
      }
    },
    {
      id: "edit.select-column",
      label: "Select the entire column",
      shortcut: "Ctrl+Space",
      enabled: hasWorkbook,
      run: (ctx) => {
        let { ranges, active: active2 } = ctx.selection.get(), cols = ranges.length ? ranges : [{ start: active2, end: active2 }];
        ctx.selection.set({
          active: active2,
          anchor: active2,
          ranges: cols.map((range2) => ({
            start: { row: 0, col: range2.start.col },
            end: { row: MAX_ROW, col: range2.end.col }
          }))
        });
      }
    },
    {
      id: "edit.select-row",
      label: "Select the entire row",
      shortcut: "Shift+Space",
      enabled: hasWorkbook,
      run: (ctx) => {
        let { ranges, active: active2 } = ctx.selection.get(), rows = ranges.length ? ranges : [{ start: active2, end: active2 }];
        ctx.selection.set({
          active: active2,
          anchor: active2,
          ranges: rows.map((range2) => ({
            start: { row: range2.start.row, col: 0 },
            end: { row: range2.end.row, col: MAX_COL }
          }))
        });
      }
    },
    {
      id: "view.formula-bar",
      label: "Formula Bar",
      icon: "formulaBar",
      checked: () => handlers.formulaBarShown(),
      run: () => handlers.setFormulaBarShown(!handlers.formulaBarShown())
    },
    {
      id: "help.keyboard-shortcuts",
      label: "Keyboard shortcuts",
      icon: "keyboard",
      shortcut: "Ctrl+/",
      run: () => handlers.showShortcuts()
    }
  ];
}
var VIEW_ICONS = {
  normalView: "M3 3h14v14H3z M3 8h14 M8 3v14",
  pageLayoutView: "M5 2h10v16H5z M7.5 6h5 M7.5 9.5h5 M7.5 13h3",
  pageBreakView: "M5 2h10v16H5z M2 10h3 M7.5 10h2 M11 10h2 M15 10h3"
}, VIEW_COMMANDS = {
  normal: "view.normal",
  pageLayout: "view.page-layout",
  pageBreak: "view.page-break-preview"
}, ZOOM_MIN = 10, ZOOM_MAX = 400, STAT_LABELS = {
  average: "Average",
  count: "Count",
  numericCount: "Numerical Count",
  min: "Minimum",
  max: "Maximum",
  sum: "Sum"
}, DEFERRED_STATS_ROWS = 2e4, STAT_ORDER = ["average", "count", "numericCount", "min", "max", "sum"], MODE_LABELS = { ready: "Ready", enter: "Enter", edit: "Edit", point: "Point" };
function cellMode(ctx) {
  let grid = ctx.grid(), mode = grid?.mode?.();
  return mode && mode in MODE_LABELS ? mode : grid?.isEditing() ? "edit" : "ready";
}
function statisticsText(ctx, shown3, limit = 1 / 0) {
  let workbook = ctx.workbook(), selection = ctx.selection.get();
  if (!workbook?.sheets?.[selection.sheet]?.rows) return "";
  let stats = selectionStats(workbook, selection.sheet, selection.ranges);
  if (stats.count < 2) return "";
  let locale = normalizeEditorLocale(ctx.locale()), parts = [];
  for (let key of STAT_ORDER) {
    if (!shown3.has(key)) continue;
    let value = key === "count" ? stats.count : key === "numericCount" ? stats.numericCount : key === "sum" ? stats.numericCount ? stats.sum : void 0 : stats[key];
    if (value === void 0) continue;
    let text3 = key === "count" || key === "numericCount" ? formatNumber(locale, value) : formatSelectionStat(workbook, stats, value);
    parts.push(`${ctx.t(STAT_LABELS[key])}: ${text3}`);
  }
  return parts.slice(0, limit).join("    ");
}
function createStatusBar(ctx, handlers) {
  defineStatusBar(), defineZoomSlider();
  for (let [name, d] of Object.entries(VIEW_ICONS)) registerIcon(name, d);
  let doc = ctx.host.ownerDocument, element = doc.createElement("office-ui-status-bar");
  element.className = "xve-status", element.setAttribute("part", "status-bar"), element.setAttribute("role", "status");
  let stats = el2(doc, "span", "xve-status-stats");
  stats.slot = "summary";
  let shown3 = /* @__PURE__ */ new Set(["average", "count", "sum"]);
  stats.addEventListener("contextmenu", (event) => {
    event.preventDefault(), openMenu(
      stats,
      STAT_ORDER.map((key) => ({
        label: ctx.t(STAT_LABELS[key]),
        checked: shown3.has(key),
        run: () => {
          shown3.has(key) ? shown3.delete(key) : shown3.add(key), refresh();
        }
      })),
      ctx.t("Customize Status Bar")
    );
  });
  let slider = doc.createElement("office-ui-zoom-slider");
  slider.slot = "end", slider.setAttribute("min", String(ZOOM_MIN)), slider.setAttribute("max", String(ZOOM_MAX));
  let signatures = createSignatureChrome(doc, () => handlers.showNotes());
  element.append(signatures.badge, stats, slider);
  let layout = statusLayout(0), zoom = () => ctx.grid()?.zoom() ?? 100;
  slider.addEventListener("input", () => handlers.setZoom(slider.value)), element.addEventListener("office-status-activate", (event) => {
    let id = event.detail.id;
    id === "notes" && handlers.showNotes();
    let command = VIEW_COMMANDS[id];
    command && ctx.commands.run(command);
  });
  let render = () => {
    let sheet = ctx.workbook()?.sheets[ctx.activeSheet()], mode = sheet?.view?.mode, hasSheet = !!sheet, count = ctx.workbook()?.warnings.length ?? 0, infoAvailable = handlers.infoAvailable?.() !== false;
    signatures.update(ctx.workbook()?.signatures, ctx.locale()), signatures.setActivatable(infoAvailable);
    let notesText = ctx.t(
      count === 1 ? "{count} compatibility note" : "{count} compatibility notes",
      { count }
    );
    element.state = {
      items: [
        { id: "mode", text: ctx.t(MODE_LABELS[cellMode(ctx)]) },
        ...ctx.readOnly() ? [{ id: "readonly", text: ctx.t("Read-only") }] : []
      ],
      toggles: [
        {
          id: "notes",
          icon: "warning",
          label: notesText,
          text: notesText,
          hidden: count === 0 || !infoAvailable
        }
      ],
      views: layout.views ? [
        { id: "normal", icon: "normalView", label: ctx.t("Normal"), pressed: !mode },
        {
          id: "pageLayout",
          icon: "pageLayoutView",
          label: ctx.t("Page Layout"),
          pressed: mode === "pageLayout",
          disabled: !hasSheet
        },
        {
          id: "pageBreak",
          icon: "pageBreakView",
          label: ctx.t("Page Break Preview"),
          pressed: mode === "pageBreakPreview",
          disabled: !hasSheet
        }
      ] : false
    };
  }, showStats = () => {
    stats.textContent = statisticsText(ctx, shown3, layout.stats);
  }, statsQueued = false, queueStats = (frame) => {
    statsQueued || (statsQueued = true, frame(
      () => setTimeout(() => {
        statsQueued = false, showStats();
      })
    ));
  }, refresh = () => {
    render(), slider.value = zoom();
    let rows = ctx.workbook()?.sheets?.[ctx.selection.get().sheet]?.rows?.size ?? 0, frame = doc.defaultView?.requestAnimationFrame?.bind(doc.defaultView);
    frame && rows > DEFERRED_STATS_ROWS ? queueStats(frame) : showStats();
  }, relocalize = () => {
    slider.setAttribute("out-label", ctx.t("Zoom out")), slider.setAttribute("in-label", ctx.t("Zoom in")), slider.setAttribute("slider-label", ctx.t("Zoom level")), stats.title = ctx.t("Right-click to choose which statistics to show"), refresh();
  };
  return relocalize(), watchStatusWidth(element, (width) => {
    layout = statusLayout(width), refresh();
  }), { element, signatureNotice: signatures.notice, refresh, relocalize };
}
var SAVE_STATE_TEXT = {
  saved: "Saved",
  dirty: "Unsaved changes",
  saving: "Saving...",
  "saved-local": "Saved to this device"
};
function createTitleBar(ctx, handlers, preferences = createQuickAccessPreferences(
  ctx.host.ownerDocument,
  "xlsx",
  (command) => handlers.isHidden(`${command.kind === "file" ? "file" : "edit"}.${command.id}`)
)) {
  defineTitleBar();
  let doc = ctx.host.ownerDocument, element = doc.createElement("office-ui-title-bar");
  element.className = "xve-titlebar", element.setAttribute("mobile-quick-access", ""), element.setAttribute("part", "title-bar");
  let toolbar = createQuickAccessToolbar({
    titleBar: element,
    preferences,
    run(command) {
      command.kind === "file" ? handlers.fileCommand(command.id) : ctx.commands.run(`edit.${command.id}`).then(() => ctx.grid()?.focus());
    }
  });
  definePresence();
  let people = doc.createElement("office-ui-presence");
  people.className = "xve-title-people", people.slot = "collaboration", people.setAttribute("max", "3"), people.hidden = true, element.append(people);
  let fileName = "", saveState = "saved", saveDetail, render = () => {
    element.state = {
      appMark: "X",
      fileName,
      status: saveDetail ?? ctx.t(SAVE_STATE_TEXT[saveState]),
      tone: saveState === "saving" ? "saving" : "idle",
      quickAccess: toolbar.render(ctx.t, (command) => {
        if (command.kind === "history") {
          let undoLabel = command.id === "undo" ? historyOf(ctx)?.undoLabel() : void 0, shortcut = command.id === "undo" ? "Ctrl+Z" : "Ctrl+Y";
          return {
            title: `${ctx.t(command.label)}${undoLabel ? ` ${ctx.t(undoLabel)}` : ""} (${shortcut})`,
            disabled: !ctx.commands.isEnabled(`edit.${command.id}`)
          };
        }
        return command.id === "save" ? { title: `${ctx.t("Save")} (Ctrl+S)` } : { disabled: command.id === "print" && !ctx.workbook() };
      }),
      search: {
        placeholder: ctx.t("Tell me what you want to do"),
        label: ctx.t("Tell me what you want to do"),
        heading: ctx.t("Best matches"),
        empty: ctx.t("No matching commands"),
        match: (query) => {
          let tabOnly = handlers.searchHidden?.();
          return searchCommands(ctx, query, (id) => handlers.isHidden(id) || !!tabOnly?.has(id)).map((command) => ({
            id: command.id,
            label: ctx.t(command.label),
            ...command.shortcut ? { category: command.shortcut } : {}
          }));
        }
      }
    };
  };
  element.addEventListener(
    "keydown",
    (event) => {
      let field2 = element.searchField;
      event.key !== "Escape" || !field2 || !event.composedPath().includes(field2) || field2.value || element.state?.search?.collapsed || queueMicrotask(() => ctx.grid()?.focus());
    },
    true
  ), element.addEventListener("office-command-search", (event) => {
    let { command: id } = event.detail, command = id ? ctx.commands.get(id) : void 0;
    command && (command.value && handlers.revealControl(command.id) || (ctx.grid()?.focus(), ctx.commands.run(command.id)));
  });
  let relocalize = () => {
    people.setAttribute("label", ctx.t("People in this session")), render();
  }, refresh = () => {
    let sharing = handlers.collaboration?.();
    people.hidden = !sharing?.active;
    let next = sharing?.active ? participants(sharing) : [];
    JSON.stringify(next) !== JSON.stringify(people.participants) && (people.participants = next), render();
  };
  return relocalize(), {
    element,
    quickAccessRow: toolbar.row,
    setFileName(value) {
      fileName = value, render();
    },
    setSaveState(value, detail) {
      saveState = value, saveDetail = value === "saving" ? detail : void 0, render();
    },
    refresh,
    relocalize,
    focusTellMe: () => element.searchField?.focus()
  };
}

// src/xlsx/toast.ts
function createToaster(doc, closeLabel) {
  let element = doc.createElement("div");
  return element.className = "xve-toasts", element.setAttribute("aria-live", "polite"), {
    element,
    show(message, kind = "info", timeoutMs = kind === "error" ? 1e4 : 6e3) {
      let toast = doc.createElement("div");
      toast.className = "xve-toast", toast.setAttribute("part", `toast toast-${kind}`), toast.dataset.kind = kind, toast.setAttribute("role", kind === "error" ? "alert" : "status");
      let text3 = doc.createElement("span");
      text3.className = "xve-toast-text", text3.textContent = message;
      let close = doc.createElement("button");
      for (close.type = "button", close.className = "xve-icon-button", close.textContent = "x", close.setAttribute("aria-label", closeLabel()), close.addEventListener("click", () => toast.remove()), toast.append(text3, close), element.append(toast); element.childElementCount > 3; ) element.firstElementChild?.remove();
      setTimeout(() => toast.remove(), timeoutMs);
    },
    clear() {
      element.replaceChildren();
    }
  };
}

// src/xlsx/chart-panes.ts
function registerChartPanes(ctx, workspace, smartArt) {
  let format2, extended, loadFormat = async () => {
    if (format2) return format2;
    let { createChartFormatPane } = await import('./chart-format-pane-TKAXSPFZ.js');
    return format2 || (format2 = createChartFormatPane(ctx), workspace.after(format2.element)), format2;
  };
  return ctx.dialogs.register(
    "format-chart-area",
    async (_ctx, arg) => (await loadFormat()).openArea(arg)
  ), ctx.dialogs.register(
    "format-chart-series",
    async (_ctx, arg) => (await loadFormat()).openSeries(arg)
  ), ctx.dialogs.register(
    "format-chart-selection",
    async (_ctx, arg) => (await loadFormat()).openTarget(arg)
  ), ctx.dialogs.register("chart-ex", async () => {
    if (!extended) {
      let { createChartExPane } = await import('./chart-ex-pane-ZNNWMKAS.js');
      extended || (extended = createChartExPane(ctx), smartArt.before(extended.element));
    }
    extended.open();
  }), {
    elements: () => [format2?.element, extended?.element].filter((element) => element !== void 0),
    refresh() {
      format2?.refresh(), extended?.refresh();
    },
    relocalize() {
      format2?.relocalize(), extended?.relocalize();
    }
  };
}

// src/xlsx/editor-shell.ts
function safeMount(name, mount) {
  try {
    mount();
  } catch (error) {
    console.error(`xlsx-editor: ${name} failed to mount`, error);
  }
}
function buildShell(core) {
  let element = core.host, { ctx } = core, doc = element.ownerDocument, root = element.shadowRoot ?? element.attachShadow({ mode: "open" }), style2 = doc.createElement("style");
  style2.textContent = editorStyleText;
  let frame = el2(doc, "section", "xve-frame"), saveState = "saved", isHidden = (id) => core.isHidden(id), quickAccess = createQuickAccessPreferences(
    doc,
    "xlsx",
    (command) => isHidden(`${command.kind === "file" ? "file" : "edit"}.${command.id}`)
  ), chrome = {
    setSaveState(state, detail) {
      saveState = state, titleBar.setSaveState(state, detail);
    },
    fileNameChanged: () => titleBar.setFileName(core.fileName)
  }, fileCommand = (command, fileName) => runFileCommand(core, command, fileName, {
    chrome,
    openBackstage: (page) => backstage.open(page),
    // Over File > Share when it is open, as in Office; its summary follows the session.
    openShare: () => share.open()
  }), closeBackstage = () => {
    backstage.close(), ribbon.focus();
  }, backstageHost = {
    ctx,
    ...core.recovery ? { recovery: core.recovery } : {},
    quickAccess,
    refreshQuickAccess: () => titleBar.refresh(),
    fileName: () => core.fileName,
    saveState: () => saveState,
    fileCommand: (command, fileName) => {
      fileCommand(command, fileName);
    },
    newFromTemplate: (id) => templateInto(core, id, chrome),
    fileProviders: () => core.fileProviders,
    openCloudFile(file) {
      openCloudFile(core, file, chrome, closeBackstage).catch(
        (cause) => reportError(core, cause)
      );
    },
    close: closeBackstage,
    options: () => ({
      locale: core.locale,
      theme: core.theme,
      author: core.authorName,
      calculation: core.calculation,
      iteration: core.iteration,
      r1c1: core.workbook?.refMode === "R1C1",
      allowFontDownloads: core.webfonts.allowed(),
      fontDownloadsLocked: core.webfonts.lock() !== void 0
    }),
    setOption(key, raw) {
      if (key === "iteration") return core.setIterativeCalculation(raw);
      if (key === "r1c1") {
        core.readOnly || core.session?.setReferenceStyle(raw === true ? "R1C1" : "A1");
        return;
      }
      if (key === "allowFontDownloads") {
        core.webfonts.lock() === void 0 && core.webfonts.setReaderAllows(raw === true);
        return;
      }
      if (key === "fontDownloadsLocked") return;
      let value = String(raw);
      key === "locale" ? element.locale = value : key === "theme" ? element.theme = value === "light" || value === "dark" ? value : "auto" : key === "author" ? element.authorName = value : core.setCalculation(value === "manual" ? "manual" : "automatic");
    },
    setProperty(key, value) {
      core.readOnly || core.session?.setDocumentProperties({ [key]: value === "" ? null : value });
    },
    passwordProtected: () => core.savePassword !== void 0,
    async setPassword() {
      if (core.readOnly || !core.workbook || isHidden(ENCRYPT_COMMAND)) return;
      let workbook = core.workbook, password = await packagePassword(ctx, true);
      password === void 0 || core.workbook !== workbook || core.readOnly || (core.savePassword = password, core.recovery?.saved(), core.dirty.set(true), emit(core.host, "workbook-change", { workbook }), backstage.relocalize());
    },
    removePassword() {
      core.readOnly || !core.workbook || isHidden(ENCRYPT_COMMAND) || (core.savePassword = void 0, core.openedEncrypted = false, core.dirty.set(true), emit(core.host, "workbook-change", { workbook: core.workbook }), backstage.relocalize());
    },
    share: {
      state: () => core.collab.state(),
      open: () => {
        fileCommand("share");
      },
      stop: () => core.collab.stop()
    },
    hiddenActions: () => core.hiddenActions,
    isHidden,
    customization: () => core.customization,
    regionContext: (region) => ({
      region,
      editor: element,
      fileName: core.fileName,
      locale: core.locale,
      canEdit: !core.readOnly,
      activeSheet: core.activeSheet,
      close: closeBackstage
    }),
    setHiddenActions(ids) {
      element.hiddenActions = ids, emit(element, "ribbon-customize", { hiddenActions: [...ids] });
    }
  }, backstage = createBackstage(backstageHost), help = createShortcutHelp(ctx, () => ctx.grid()?.focus());
  ctx.commands.registerAll(
    shellCommands({
      fileCommand: (command) => {
        fileCommand(command);
      },
      openBackstage: (page) => backstage.open(page),
      encrypt: () => {
        backstageHost.setPassword?.();
      },
      showShortcuts: () => help.open(),
      formulaBarShown: () => element.showFormulaBar,
      setFormulaBarShown: (shown3) => element.showFormulaBar = shown3
    })
  ), safeMount("commands", () => installCommands(ctx));
  let ribbon = createRibbon(ctx, {
    openBackstage: () => backstage.open("info"),
    isHidden,
    hiddenTabs: () => core.customization.hiddenTabs
  }), ribbonActions = createRibbonActions(ctx, {
    isHidden,
    setReadOnly: (readOnly) => element.readOnly = readOnly,
    collaboration: () => core.collab.state()
  });
  ribbon.element.append(ribbonActions.element);
  let titleBar = createTitleBar(
    ctx,
    {
      isHidden,
      searchHidden: () => commandsOnlyInTabs(ribbonTabs(), core.customization.hiddenTabs),
      fileCommand: (command) => {
        fileCommand(command);
      },
      collaboration: () => core.collab.state(),
      revealControl(id) {
        let control = ribbon.element.querySelector(
          `.ribbon-panel [data-command="${id.replace(/["\\]/g, "")}"]`
        ), tab = control?.closest(".ribbon-panel")?.dataset.tab;
        return !control || !tab ? false : (ribbon.selectTab(tab), (control.querySelector("input") ?? control).focus(), true);
      }
    },
    quickAccess
  ), statusBar = createStatusBar(ctx, {
    showNotes: () => backstage.open("info"),
    infoAvailable: () => !core.customization.fileHidden,
    setZoom: (percent) => {
      ctx.commands.get("view.set-zoom") ? ctx.commands.run("view.set-zoom", percent) : ctx.grid()?.setZoom(percent), core.requestRender();
    }
  }), toaster = createToaster(doc, () => ctx.t("Close")), workspace = el2(doc, "div", "xve-workspace"), selectionPane = createSelectionPane(ctx), commentsPane = createCommentsPaneSlot(ctx), accessibilityPane = createAccessibilityPaneSlot(ctx), pivotPane = createPivotFieldsPaneSlot(ctx), smartArt = createSmartArtController(ctx), canvasRow = el2(doc, "div", "xve-canvas-row");
  canvasRow.dataset.officeAddInDock = "";
  let formulaRow = el2(doc, "div", "xve-formula-row"), gridHost = el2(doc, "div", "xve-grid-host"), tabsRow = el2(doc, "div", "xve-tabs-row"), empty = el2(doc, "div", "xve-empty"), emptyText = el2(doc, "p");
  empty.append(emptyText), workspace.append(formulaRow, gridHost, tabsRow, empty), canvasRow.append(
    workspace,
    smartArt.element,
    selectionPane.element,
    commentsPane.element,
    accessibilityPane.element,
    pivotPane.element
  );
  let chartPanes = registerChartPanes(ctx, workspace, smartArt.element), vbaNotices = el2(doc, "div");
  core.vbaNotices = vbaNotices, frame.append(
    titleBar.element,
    ribbon.element,
    titleBar.quickAccessRow,
    statusBar.signatureNotice,
    vbaNotices,
    canvasRow,
    statusBar.element,
    backstage.element,
    help.element,
    toaster.element
  ), root.append(style2, frame), titleBar.setFileName(core.fileName), safeMount("formula bar", () => mountFormulaBar(ctx, formulaRow)), safeMount("grid", () => mountGrid(ctx, gridHost));
  let pageViews;
  safeMount("page views", () => {
    pageViews = mountPageViews(ctx, gridHost, () => core.fileName);
  }), safeMount("sheet tabs", () => mountSheetTabs(ctx, tabsRow)), gridHost.querySelector('[part~="grid"]') || gridHost.setAttribute("part", "grid"), tabsRow.querySelector('[part~="sheet-tabs"]') || tabsRow.setAttribute("part", "sheet-tabs"), formulaRow.querySelector('[part~="formula-bar"]') || formulaRow.setAttribute("part", "formula-bar");
  let regions = () => [
    ribbon.element,
    formulaRow,
    gridHost,
    tabsRow,
    ...chartPanes.elements(),
    smartArt.element,
    selectionPane.element,
    commentsPane.element,
    accessibilityPane.element,
    pivotPane.element,
    statusBar.element
  ].filter((region) => region.getClientRects().length), focusRegion = (region) => {
    if (region === ribbon.element) return ribbon.focus();
    if (region === gridHost) return ctx.grid()?.focus();
    modalFocusableElements(region).find((stop) => stop.getClientRects().length)?.focus();
  };
  installKeyboard(ctx, (action) => {
    if (action === "help") return help.open();
    if (action === "keytips") return ribbon.showKeyTips();
    if (action === "context-menu") {
      let target52 = root.activeElement ?? gridHost, box = target52.getBoundingClientRect();
      target52.dispatchEvent(
        new MouseEvent("contextmenu", {
          bubbles: true,
          composed: true,
          cancelable: true,
          clientX: box.left + 8,
          clientY: box.top + 8
        })
      );
      return;
    }
    let list = regions(), active2 = root.activeElement, at = list.findIndex((region) => active2 && region.contains(active2)), step2 = action === "next-region" ? 1 : -1, from = at >= 0 ? at : step2 > 0 ? -1 : list.length;
    hideKeyTips();
    for (let i = 1; i <= list.length; i++) {
      let region = list[(from + step2 * i + list.length * 2) % list.length];
      focusRegion(region);
      let now = root.activeElement;
      if (now && region.contains(now)) return;
    }
  });
  let share = attachShareDialog({
    container: root,
    host: {
      state: () => core.collab.state(),
      start: (options) => core.collab.start(options),
      stop: () => core.collab.stop()
    },
    roomPrefix: "book",
    defaults: () => ({ userName: core.authorName }),
    locale: () => core.locale,
    note: () => ctx.t(
      "Cell values, formulas, formats, sheets, rows, columns, merges and names are shared. Charts, pictures, comments, conditional formats, data validation, tables and page setup stay in this window."
    )
  });
  return element.addEventListener("collaboration-change", () => {
    backstage.refresh("share"), share.refresh();
  }), core.shell = {
    render() {
      ribbon.refresh(), titleBar.refresh(), ribbonActions.refresh(), statusBar.refresh(), pageViews?.refresh(), chartPanes.refresh(), smartArt.refresh(), selectionPane.refresh(), commentsPane.refresh(), accessibilityPane.refresh(), pivotPane.refresh(), titleBar.setFileName(core.fileName), core.dirty.dirty && saveState !== "dirty" && saveState !== "saving" && chrome.setSaveState("dirty"), !core.dirty.dirty && saveState === "dirty" && chrome.setSaveState("saved"), empty.hidden = !!core.workbook;
      let message = ctx.t(
        core.customization.fileHidden ? "No workbook is open." : "Open a workbook or create a new one from the File tab."
      );
      emptyText.textContent !== message && (emptyText.textContent = message);
    },
    toast: (message, kind) => toaster.show(message, kind),
    relocalize() {
      element.setAttribute("aria-label", ctx.t("Spreadsheet editor")), ribbon.rebuild(), titleBar.relocalize(), ribbonActions.relocalize(), statusBar.relocalize(), backstage.relocalize(), share.relocalize(), chartPanes.relocalize(), smartArt.relocalize(), core.requestRender();
    }
  }, element.setAttribute("role", "region"), core.shell.relocalize(), {
    ribbon,
    titleBar,
    backstage,
    chrome,
    saveState: () => saveState,
    fileCommand,
    share
  };
}

// src/xlsx/copy-gate.ts
var editorDrag = (type) => type.startsWith("application/x-xve-");
function attachCopyGate(host, ctx) {
  let hidden = (cut) => customizationOf(ctx).commands.has(cut ? "edit.cut" : "edit.copy");
  for (let type of ["copy", "cut"])
    host.addEventListener(
      type,
      (event) => {
        !hidden(type === "cut") || hasOwnClipboard(event) || (event.preventDefault(), event.stopPropagation());
      },
      true
    );
  host.addEventListener("dragstart", (event) => {
    hidden(false) && !hasOwnClipboard(event) && refuseDragOut(event, editorDrag);
  });
}

// src/xlsx/calc-preparation.ts
var ACTIVITY = ["keydown", "wheel", "pointerdown", "touchmove"];
function windowScheduler(view) {
  let clock = () => (view?.performance ?? performance).now(), later = (run, ms) => {
    let id = setTimeout(run, ms);
    return () => clearTimeout(id);
  };
  return {
    now: clock,
    later,
    afterPaint(run) {
      if (!view || typeof view.requestAnimationFrame != "function") return later(run, 0);
      let cancelTimer, id = view.requestAnimationFrame(() => {
        cancelTimer = later(run, 0);
      });
      return () => {
        view.cancelAnimationFrame(id), cancelTimer?.();
      };
    },
    idle(run) {
      if (view && typeof view.requestIdleCallback == "function") {
        let id = view.requestIdleCallback(run);
        return () => view.cancelIdleCallback(id);
      }
      let start = clock();
      return later(() => run({ timeRemaining: () => 8 - (clock() - start) }), 1);
    }
  };
}
var CalcPreparation = class {
  constructor(host, busy, scheduler = windowScheduler(host.ownerDocument.defaultView)) {
    this.busy = busy;
    this.scheduler = scheduler;
    let active2 = () => {
      this.lastActivity = this.scheduler.now();
    };
    for (let type of ACTIVITY) host.addEventListener(type, active2, { passive: true });
  }
  busy;
  scheduler;
  session;
  cancel;
  lastActivity = Number.NEGATIVE_INFINITY;
  /** Prepares `session` (the workbook just opened) after the next paint; stops earlier work. */
  start(session) {
    this.stop(), session && (this.session = session, this.cancel = this.scheduler.afterPaint(() => this.next()));
  }
  stop() {
    this.cancel?.(), this.cancel = void 0, this.session = void 0;
  }
  /** Whether work is still waiting (tests and diagnostics). */
  get pending() {
    return this.session !== void 0;
  }
  next() {
    this.cancel = this.scheduler.idle((deadline) => this.slice(deadline));
  }
  slice(deadline) {
    this.cancel = void 0;
    let session = this.session;
    if (!session) return;
    let quietFor = this.scheduler.now() - this.lastActivity;
    if (this.busy() || quietFor < 250) {
      let wait = Math.max(250 - quietFor, 50);
      this.cancel = this.scheduler.later(() => this.next(), wait);
      return;
    }
    let end = this.scheduler.now() + Math.min(8, Math.max(deadline.timeRemaining(), 1)), done = true;
    try {
      done = session.prepareCalculation({ timeRemaining: () => end - this.scheduler.now() });
    } catch {
    }
    done ? this.session = void 0 : this.next();
  }
};

// src/xlsx/font-downloads.ts
var FONT_DOWNLOADS_KEY = "ooxml.xlsx.allowFontDownloads", memory;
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

// src/xlsx/webfonts.ts
var XLSX_WEBFONT_LINK_ID = "xlsx-editor-webfonts", OFF = { href: null, families: [], unavailable: [], timedOut: false }, instances2 = 0, XlsxWebfonts = class {
  /** The host's `googleFonts` value, as given. */
  option = void 0;
  /** This editor's managed `<link>` id (one per editor, so two editors never fight over it). */
  linkId;
  #owner;
  #prepared = /* @__PURE__ */ new WeakMap();
  #lastKey;
  #fonts;
  #stopFonts;
  #queued = false;
  #onFonts = () => this.schedule();
  constructor(owner) {
    this.#owner = owner, instances2 += 1, this.linkId = instances2 === 1 ? XLSX_WEBFONT_LINK_ID : `${XLSX_WEBFONT_LINK_ID}-${instances2}`;
  }
  /** The option the loader uses: the host's value when set, else the reader's choice. */
  effective() {
    return effectiveFontDownloads(this.option, readerAllowsFontDownloads());
  }
  /** The value the Trust Center toggle shows read-only, or `undefined` when the reader decides. */
  lock() {
    return fontDownloadLock(this.option);
  }
  /** Whether the Trust Center toggle is on: the host's locked value, else the reader's choice. */
  allowed() {
    return this.lock() ?? readerAllowsFontDownloads();
  }
  /** The reader's Trust Center choice: stored, and applied to the open workbook at once. */
  setReaderAllows(allow) {
    setReaderAllowsFontDownloads(allow), this.apply();
  }
  /** The CSS2 base the option requests, or `null` when the fallback is off (the default). */
  base() {
    return resolveGoogleFontsCss2Base(this.effective(), null, "xlsx-editor");
  }
  /**
   * After the host value or the reader's choice changed: on, prepare the open workbook's faces
   * and measure again; off, remove the stylesheets and repaint with installed or substitute fonts.
   */
  apply() {
    if (this.base() !== null) {
      this.shown(this.#owner.workbook());
      return;
    }
    this.#off(this.#owner.host.ownerDocument), this.schedule();
  }
  /** Removes this editor's links and forgets the waits they served. */
  #off(doc) {
    syncGoogleWebfontStylesheet(doc, this.linkId, null), this.#prepared = /* @__PURE__ */ new WeakMap(), this.#lastKey = void 0;
  }
  /**
   * Start downloading the faces the file declares before it is parsed (see `prefetchWebfonts`),
   * so they are usually ready when {@link prepare} waits. Never throws.
   */
  prefetch(bytes) {
    let doc = this.#owner.host.ownerDocument;
    doc?.head && prefetchWebfontsLazily(
      { document: doc, linkId: this.linkId, bytes, base: this.base() },
      () => this.base()
    );
  }
  /**
   * Injects the stylesheet for the workbook's missing fonts and waits (bounded) for their faces.
   * Off, it removes this editor's link. Never rejects; one wait per workbook and base.
   */
  prepare(workbook) {
    let doc = this.#owner.host.ownerDocument, base = this.base();
    if (base === null)
      return this.#off(doc), Promise.resolve(OFF);
    let cached = this.#prepared.get(workbook);
    if (cached?.base === base) return cached.promise;
    let runs;
    try {
      runs = collectWorkbookWebfontRuns(workbook);
    } catch {
      return Promise.resolve(OFF);
    }
    this.#lastKey = webfontRunsKey(base, runs);
    let entry = { base, settled: false, promise: Promise.resolve(OFF) };
    return entry.promise = prepareWebfontsLazily(
      { document: doc, linkId: this.linkId, runs, base },
      () => this.base()
    ).catch(() => OFF).finally(() => {
      entry.settled = true;
    }), this.#prepared.set(workbook, entry), entry.promise;
  }
  /**
   * After a workbook edit (such as picking a new font): requests newly referenced faces when the
   * workbook's font set changed, and remeasures once they arrive.
   */
  refresh(workbook) {
    if (!workbook) return;
    let base = this.base();
    if (base === null) return;
    let runs;
    try {
      runs = collectWorkbookWebfontRuns(workbook);
    } catch {
      return;
    }
    webfontRunsKey(base, runs) !== this.#lastKey && (this.#prepared.delete(workbook), this.prepare(workbook).then((readiness) => {
      readiness.families.length && this.#owner.workbook() === workbook && this.schedule();
    }));
  }
  /**
   * A workbook is on screen (opened, assigned, or the option changed): prepare its faces when
   * that has not happened yet, and measure again once they arrive.
   */
  shown(workbook) {
    if (!workbook) {
      this.base() === null && this.#off(this.#owner.host.ownerDocument);
      return;
    }
    let waited = this.#prepared.get(workbook), ready = waited?.settled === true && waited.base === this.base();
    this.prepare(workbook).then((readiness) => {
      !ready && readiness.families.length && this.#owner.workbook() === workbook && this.schedule();
    });
  }
  /** Coalesces face arrivals into one remeasure per frame while connected. */
  schedule() {
    if (this.#queued || !this.#owner.host.isConnected) return;
    this.#queued = true;
    let view = this.#owner.host.ownerDocument.defaultView, run = () => {
      this.#queued = false, this.#owner.host.isConnected && this.#owner.workbook() && this.#owner.remeasure();
    };
    view?.requestAnimationFrame ? view.requestAnimationFrame(run) : setTimeout(run, 0);
  }
  /**
   * Listens for faces that arrive after the bounded wait (any font the grid draws) and for host
   * fonts added or removed by any editor of the page (`onFontSetChange`).
   */
  connect() {
    let fonts = this.#owner.host.ownerDocument.fonts;
    !fonts || typeof fonts.addEventListener != "function" || this.#fonts === fonts || (this.disconnect(), this.#fonts = fonts, this.#stopFonts = onFontSetChange(fonts, this.#onFonts));
  }
  disconnect() {
    this.#stopFonts?.(), this.#stopFonts = void 0, this.#fonts = void 0;
  }
};

// src/xlsx/collaboration-session.ts
function createRoomSession(collab, xlsx, options, defaultName) {
  return collab.openCollaborationSession(options, {
    defaultName,
    broadcastPrefix: "ooxml-xlsx:",
    initialPresence: {},
    sanitizePayload: xlsx.sanitizeXlsxPresence
  }).session;
}

// src/xlsx/collaboration-types.ts
var OFF_STATE = Object.freeze({
  active: false,
  roomId: void 0,
  status: "off",
  synced: false,
  people: []
});

// src/xlsx/collaboration.ts
var loadRuntime = () => Promise.all([import('ooxml-core/collab'), import('ooxml-core/xlsx/collab')]);
function presenceRange(selection) {
  let { row: row2, col } = selection.active;
  return selection.ranges.find(
    (r) => row2 >= r.start.row && row2 <= r.end.row && col >= r.start.col && col <= r.end.col
  ) ?? selection.ranges[selection.ranges.length - 1] ?? {
    start: selection.active,
    end: selection.active
  };
}
var XlsxCollaboration = class {
  constructor(host, load = loadRuntime) {
    this.host = host;
    this.load = load;
  }
  host;
  load;
  #active;
  #starting;
  /** Bumped by every stop, so a join still loading the runtime is abandoned. */
  #epoch = 0;
  #wanted;
  /** The options of the room joined or being joined. */
  #joined;
  /** The room left by `park`, joined again by `resume`. */
  #parked;
  #lost = false;
  #connected = false;
  #listeners = /* @__PURE__ */ new Set();
  get active() {
    return this.#active !== void 0;
  }
  /** Joined or joining. */
  get busy() {
    return this.#active !== void 0 || this.#starting !== void 0;
  }
  /** The options of the declarative `collaboration` property, if set. */
  get wanted() {
    return this.#wanted;
  }
  /**
   * Declarative sharing: while set, the open workbook is shared in that room, and a workbook
   * opened later joins it too (the room's content wins when it already has one). Undefined stops.
   */
  want(options) {
    options !== this.#wanted && (this.#wanted = options, this.#leave(), this.resume());
  }
  /** Leaves the room before the workbook is replaced; true when it was shared. */
  suspend() {
    let was = this.busy;
    return this.#leave(), was;
  }
  /**
   * Leaves the room while the editor is off the page (the session's timers would otherwise keep it
   * alive), remembering it for `resume`. A session the host passed in stays alive.
   */
  park() {
    let joined = this.#joined;
    this.#leave(), this.#parked = joined;
  }
  /** Joins the wanted room, or the one `park` left, with the workbook now open. */
  resume() {
    let wanted = this.#wanted ?? this.#parked;
    !wanted || this.busy || !this.host.edit() || (this.#parked = void 0, this.start(wanted).catch((error) => {
      let failure = asError(error);
      this.host.toast(this.host.t(failure.message), "error"), this.host.error(failure);
    }));
  }
  /** Joins a room. Rejects when one is active, no workbook is open or the room is invalid. */
  start(options) {
    if (this.#active || this.#starting)
      return Promise.reject(new Error("Stop the current collaboration session first."));
    let starting = this.#start(options).finally(() => {
      this.#starting === starting && (this.#starting = void 0, this.#active || (this.#joined = void 0));
    });
    return this.#starting = starting, this.#joined = options, starting;
  }
  async #start(options) {
    if (!this.host.edit()) throw new Error("Open or create a workbook before sharing it.");
    let epoch = this.#epoch, [collab, xlsx] = await this.load();
    if (epoch !== this.#epoch) return;
    let edit = this.host.edit();
    if (!edit) throw new Error("Open or create a workbook before sharing it.");
    if (edit.workbook.sheets.forEach((sheet, index) => {
      sheet.activeNamedView && edit.showNamedSheetView(index);
    }), epoch !== this.#epoch || this.host.edit() !== edit) return;
    let session = options.session ?? createRoomSession(collab, xlsx, options, this.host.userName()), leftOutShown = false, binding = xlsx.bindWorkbookSession(session, edit, {
      onError: (error) => this.host.error(asError(error)),
      // Once per session: a dismissed notice does not return with every remote change.
      onLeftOut: () => {
        leftOutShown || (leftOutShown = true, this.host.toast(this.host.t(collab.LEFT_OUT_MESSAGE), "warning"));
      }
    }), active2 = { collab, session, binding, owned: !options.session, stop: [] };
    this.#active = active2, this.#lost = false, this.#connected = session.status === "connected";
    let publish = (selection) => binding.setSelection(selection.sheet, presenceRange(selection));
    active2.stop.push(
      this.host.selection.onChange(publish),
      session.on("peers", () => this.#changed()),
      session.on("synced", () => this.#changed()),
      session.on("status", (status) => this.#status(status)),
      session.on("error", (error) => {
        collab.isUpdateRefusal(error) && this.host.toast(this.host.t(error.message), "error"), this.host.error(error);
      }),
      edit.onChange((change) => {
        change.external && this.#notify();
      })
    ), this.host.setRoleReadOnly(session.role === "viewer"), publish(this.host.selection.get()), this.#changed();
  }
  /**
   * Leaves the room and forgets the `collaboration` property. A session the host passed in stays
   * alive; one the editor made is destroyed.
   */
  stop() {
    this.#wanted = void 0, this.#leave();
  }
  #leave() {
    this.#epoch++, this.#starting = void 0, this.#joined = this.#parked = void 0;
    let active2 = this.#active;
    if (active2) {
      this.#active = void 0;
      for (let stop of active2.stop) stop();
      active2.binding.dispose(), active2.owned && active2.session.destroy(), this.host.setRoleReadOnly(false), this.#changed();
    }
  }
  /** Restarts the connection, keeping the shared workbook and queued changes. */
  reconnect() {
    this.#active?.session.reconnect();
  }
  /** The binding's history while shared (only this window's edits), else undefined. */
  history() {
    let binding = this.#active?.binding;
    if (binding)
      return {
        undo: () => binding.undo(),
        redo: () => binding.redo(),
        canUndo: () => binding.canUndo(),
        canRedo: () => binding.canRedo(),
        undoLabel: () => {
        },
        redoLabel: () => {
        }
      };
  }
  remoteSelections() {
    return this.#active?.binding.remoteSelections() ?? [];
  }
  onRemoteChange(listener) {
    return this.#listeners.add(listener), () => {
      this.#listeners.delete(listener);
    };
  }
  state() {
    let active2 = this.#active;
    return active2 ? active2.collab.collaborationStateOf(active2.session) : OFF_STATE;
  }
  #status(status) {
    let { t } = this.host;
    status === "connected" ? (this.#lost && this.host.toast(t("Reconnected. Changes made while offline were sent."), "info"), this.#lost = false, this.#connected = true) : (status === "disconnected" || status === "error") && this.#connected && !this.#lost && // A refusal was already explained, and the connection does not come back by itself.
    !this.#active?.session.refusal && (this.#lost = true, this.host.toast(
      t("Connection lost. Keep working; your changes are sent when it returns."),
      "warning"
    )), this.#changed();
  }
  #notify() {
    for (let listener of [...this.#listeners]) listener();
  }
  #changed() {
    this.#notify(), this.host.changed(this.state());
  }
};
function collaborationFor(core) {
  let { host } = core;
  return new XlsxCollaboration({
    edit: () => core.session,
    selection: core.selection,
    userName: () => core.authorName,
    t: core.ctx.t,
    toast: (message, kind) => core.shell?.toast(message, kind),
    error: (error) => emit(host, "workbook-error", { error, message: core.ctx.t(error.message) }),
    changed: (state) => {
      emit(host, "collaboration-change", state), core.requestRender();
    },
    setRoleReadOnly: (locked2) => core.setRoleReadOnly(locked2)
  });
}
function asError(error) {
  return error instanceof Error ? error : new Error(String(error));
}
var keyOf = (match) => `${match.sheet}:${match.row}:${match.col}`;
function findOperations(core) {
  let ctx = core.ctx, available = () => !!(core.host.isConnected && core.session && !core.loading), replaceable = (match) => {
    let workbook = core.workbook, ws = workbook?.sheets[match.sheet];
    return !workbook || !ws ? false : ws.protection?.sheet ? styleAt(workbook, effectiveStyleId(ws, match.row, match.col)).protection?.locked === false : true;
  }, at = (match) => match.sheet === core.activeSheet && match.row === core.selection.get().active.row && match.col === core.selection.get().active.col, select2 = (match) => !available() || !core.workbook?.sheets[match.sheet] ? false : (selectOn(ctx, match.sheet, { start: match, end: match }), core.requestRender(), true), findAll = (query) => available() && query.text ? core.session?.findAll(query) ?? [] : [], refusals = (query, replacement, options, candidates) => {
    let session = core.session;
    if (!(options?.validate ?? core.validateReplace) || !session) return;
    let typed = query.lookIn === "comments" ? query : { ...query, lookIn: "formulas" }, wanted = new Set(candidates.map(keyOf)), result = validateReplacements(
      session,
      typed,
      replacement,
      findAll(typed).filter((match) => wanted.has(keyOf(match)))
    );
    return result.refused.length && options?.onRefused?.(result.refused), new Set(result.refused.map((cell) => keyOf({ ...cell, text: cell.value })));
  }, findNext = (query, options) => {
    if (!commitPending(core)) return;
    let active2 = core.selection.get().active, match = stepMatch(
      findAll(query),
      core.activeSheet,
      active2.row,
      active2.col,
      query.order === "columns",
      options?.backwards === true
    );
    return match && select2(match) ? match : void 0;
  };
  return {
    canReplace: () => canEditNow(core),
    findAll,
    findNext,
    select: select2,
    replace(query, replacement, options) {
      if (!canEditNow(core) || !commitPending(core) || !canEditNow(core)) return false;
      let current = findAll(query).find((match) => at(match) && replaceable(match)), refused = current ? refusals(query, replacement, options, [current]) : void 0, replaced = current && !refused?.has(keyOf(current)) ? !!core.session?.replaceOne(query, replacement, current) : false;
      return replaced && core.requestRender(), findNext(query), replaced;
    },
    replaceAll(query, replacement, options) {
      if (!canEditNow(core) || !commitPending(core) || !canEditNow(core)) return 0;
      let session = core.session;
      if (!session) return 0;
      let matches = findAll(query), count = 0, refused = refusals(query, replacement, options, matches.filter(replaceable));
      return !refused?.size && matches.every(replaceable) ? count = session.replaceAll(query, replacement) : session.batch("Replace All", () => {
        for (let match of matches)
          replaceable(match) && !refused?.has(keyOf(match)) && session.replaceOne(query, replacement, match) && count++;
      }), count && core.requestRender(), count;
    }
  };
}
function insertFunctionOperations(core) {
  let ctx = core.ctx, doc = (info) => ({
    name: info.name,
    category: info.category,
    syntax: info.syntax,
    description: ctx.t(info.description)
  });
  return {
    categories: () => [...new Set(FUNCTION_CATALOG.map((f) => f.category))].sort(),
    search(options = {}) {
      let found = searchFunctions(options.text ?? ""), category = options.category ?? "all";
      if (category === "all") return found.map(doc);
      if (category === "recent") {
        let recent2 = new Set(recentFunctions());
        return found.filter((f) => recent2.has(f.name)).map(doc);
      }
      return found.filter((f) => f.category === category).map(doc);
    },
    canInsert: () => canEditNow(core),
    insert(name, args) {
      if (!canEditNow(core) || !FUNCTION_CATALOG.some((f) => f.name === name)) return;
      let call = args === void 0 ? `${name}(` : `${name}(${args})`, bridge = editBridge(ctx), draft = bridge.state();
      if (!draft.editing) {
        let text4 = `=${call}`;
        return bridge.begin({ text: text4, caret: text4.length, mode: "edit", source: "bar" }) ? (noteFunctionUse(name), core.requestRender(), { text: text4, caret: text4.length }) : void 0;
      }
      if (draft.text !== "" && !draft.text.startsWith("=")) return;
      let base = draft.text === "" ? "=" : draft.text, at = Math.min(Math.max(draft.caret, 1), base.length), text3 = base.slice(0, at) + call + base.slice(at), next = at + call.length;
      return bridge.update(text3, next, "bar"), noteFunctionUse(name), core.requestRender(), { text: text3, caret: next };
    }
  };
}

// src/xlsx/host-open.ts
var NEEDS_EDIT = ["onOpenFormatCells", "onOpenInsertFunction"];
function workflowAvailable(core, name) {
  return !!(core.host.isConnected && core.surfaceActions[name] && (!NEEDS_EDIT.includes(name) || canEditNow(core)));
}
function openWorkflow(core, name) {
  if (!workflowAvailable(core, name) || core.loading || !commitPending(core)) return false;
  let context = actionContext(core), actions = core.surfaceActions;
  return name === "onOpenFormatCells" ? actions[name]?.({ ...context, ...formatCellsOperations(core) }) : name === "onOpenFindReplace" ? actions[name]?.({ ...context, ...findOperations(core) }) : name === "onOpenInsertFunction" ? actions[name]?.({ ...context, ...insertFunctionOperations(core) }) : actions[name]?.(context), true;
}

// src/xlsx/editor-core.ts
var EditorCore = class {
  constructor(host) {
    this.host = host;
    this.vba = new ProductVba(
      host,
      () => host.shadowRoot && this.vbaNotices && this.workbook ? {
        product: "excel",
        appName: "Microsoft Excel",
        dialogs: host.shadowRoot,
        notices: this.vbaNotices,
        fileName: () => this.fileName,
        locale: () => this.locale,
        readOnly: () => this.readOnly || !!this.collab.wanted,
        officeHost: async (signal, basic) => (await import('./vba-host-57CY6LTZ.js')).workbookVbaHost(this, signal, basic),
        documentModules: () => this.workbook ? workbookModulePlan(this.workbook) : ["ThisWorkbook"],
        worksheetModules: () => this.workbook ? worksheetModulePlan(this.workbook) : [],
        onWorksheetModules: (names, detached, missing, originals) => {
          this.workbook && bindWorksheetModules(this.workbook, names, detached, missing, originals);
        },
        onProjectCreated: () => {
          this.session ? this.session.bindNewVbaProject() : this.workbook && workbookModulePlan(this.workbook, true);
        },
        prepareModuleRename: (module, name, procedures) => this.session?.prepareButtonMacroRename(module, name, procedures),
        onChange: () => {
          this.revision++, this.dirty.set(true), this.requestRender(), this.workbook && emit(host, "workbook-change", { workbook: this.workbook });
        },
        onNotice: (message) => this.shell?.toast(message, "warning")
      } : null
    ), this.dirty = new DirtyState((dirty) => {
      emit(host, "dirty-change", { dirty }), this.requestRender();
    });
    let report3 = (what, error) => {
      let message = error instanceof Error ? error.message : String(error);
      this.shell?.toast(
        this.ctx.t("{what} failed: {message}", {
          what: this.ctx.t(what),
          message: this.ctx.t(message)
        }),
        "error"
      );
      let failure = error instanceof Error ? error : new Error(message);
      emit(host, "workbook-error", { error: failure, message });
    };
    this.commands = createCommandRegistry(() => this.ctx, {
      onError: (id, error) => report3(this.commands.get(id)?.label ?? id, error),
      isHidden: (id) => this.isHidden(id)
    }), this.dialogs = createDialogRegistry(
      () => this.ctx,
      (name, error) => report3(name, error)
    ), this.selection.onChange((selection) => {
      selection.sheet === this.activeSheet && this.sheetSelections.remember(this.shownSheet, selection);
      let detail = {
        sheet: selection.sheet,
        ref: selectionRef(selection),
        active: activeRef(selection)
      }, sheet = this.workbook?.sheets[selection.sheet];
      sheet && sheet === this.selectionSheet && !selection.drawing && selection.sheet === this.activeSheet && this.selectionAddress !== detail.ref && this.vba.worksheetEvent({ kind: "SelectionChange", sheet, areas: selection.ranges }), this.selectionSheet = sheet, this.selectionAddress = detail.ref, this.ctx.emit("selection-change", detail), this.requestRender();
    }), this.ctx = this.createContext(), auditState(this.ctx).rules = savedErrorRules(), provideCustomization(this.ctx, () => this.customization), attachCopyGate(host, this.ctx), provideContextMenuHost(this.ctx, {
      handler: () => this.surfaceActions.onContextMenu,
      itemsHook: () => this.surfaceActions.onContextMenuItems,
      available: (name) => workflowAvailable(this, name),
      delegate: (name) => openWorkflow(this, name)
    }), editBridge(this.ctx).onChange(() => {
      let draft = editBridge(this.ctx).state();
      this.editError && (!draft.editing || draft.text !== this.editError.text) && (this.editError = null), this.host.dispatchEvent(new CustomEvent("editor-state-change"));
    }), this.collab = collaborationFor(this), this.calcPreparation = new CalcPreparation(host, () => !!this.gridController?.isEditing()), this.webfonts = new XlsxWebfonts({
      host,
      workbook: () => this.workbook,
      remeasure: () => this.gridController?.remeasure?.()
    }), this.hostFonts = new XlsxHostFonts({ host, relayout: () => this.webfonts.schedule() });
  }
  host;
  vba;
  vbaNotices;
  recovery;
  workbook;
  session;
  activeSheet = 0;
  /**
   * Effective: the host's `readOnly`, a collaboration `viewer` role, or `capabilities.edit` off.
   * Each lock is kept on its own, so lifting one never lifts another.
   */
  readOnly = false;
  #hostReadOnly = false;
  #roleReadOnly = false;
  #fileReadOnly = false;
  #reportedHost = false;
  /** The zoom last announced with `zoom-change`; a new editor starts at 100%. */
  #reportedZoom = 100;
  /** The host's `customization` object, as given, and its resolution. */
  customizationInput = null;
  customization = EMPTY_EXCEL_CUSTOMIZATION;
  locale = "en";
  authorName = DEFAULT_AUTHOR_NAME;
  fileName = DEFAULT_FILE_NAME;
  theme = "auto";
  showToolbar = true;
  showFormulaBar = true;
  /** Replace and Replace All check data validation (`validateReplace`); Excel's do not. */
  validateReplace = false;
  themeColors = {};
  appliedThemeVars = [];
  hiddenActions = [];
  loadGeneration = 0;
  /** Counts the files shown; an edited copy of the open one (`replaceContent`) is the same file. */
  fileGeneration = 0;
  /** Counts the edits, so content read meanwhile is never shown over one (`replaceContent`). */
  revision = 0;
  loading = false;
  savePassword;
  /** Retain the need for encryption, never the password used to open the file. */
  openedEncrypted = false;
  shell;
  /** Host callbacks that stand in for dialogs when the editor mounts without application UI. */
  surfaceActions = {};
  /** Where File > Save and Open go instead of a download and the file picker (`storage`). */
  storage = void 0;
  /**
   * The storage of the workbook opened from a cloud place (File > Open > OneDrive): Save and
   * Save As go there instead of `storage`, until another workbook is shown.
   */
  fileStorage = void 0;
  /** Cloud places File > Open offers next to "This device" (`fileProviders`). */
  fileProviders = [];
  imageProvider;
  calculationProviders = {
    image: {
      resolve: (request) => this.imageProvider ? this.imageProvider.resolve(request) : cellError("#BLOCKED!"),
      getImage: (source) => this.imageProvider?.getImage?.(source)
    }
  };
  /** The validation failure of the cell edit in progress; cleared once the draft changes or ends. */
  editError = null;
  selection = createSelectionModel();
  commands;
  dialogs;
  dirty;
  ctx;
  /** Co-editing over `ooxml-core/collab`; undo and redo go through it while shared. */
  collab;
  /** Builds the formula graph in idle time after a workbook opens. */
  calcPreparation;
  /** The `googleFonts` webfont fallback (off unless the host sets it). */
  webfonts;
  limits;
  /** The host's `fonts`: font files registered before a loaded workbook is first shown. */
  hostFonts;
  gridController;
  modelListeners = /* @__PURE__ */ new Set();
  stopSession;
  renderQueued = false;
  lastSelection = "";
  selectionSheet;
  selectionAddress = "";
  sheetSelections = new SheetSelections();
  /** The worksheet object on screen, to notice sheets inserted, moved or deleted around it. */
  shownSheet;
  moduleSheets = [];
  /** Automatic or manual calculation: the workbook's own mode (`calcPr calcMode`). */
  get calculation() {
    return this.workbook?.calcMode === "manual" ? "manual" : "automatic";
  }
  createContext() {
    let core = this;
    return {
      host: core.host,
      get root() {
        return core.host.shadowRoot;
      },
      session: () => core.session,
      macroShortcut: (key) => canEditNow(core) && !core.collab.wanted ? core.vba.macroShortcut(key) : void 0,
      buttonMacros: () => canEditNow(core) && !core.collab.wanted ? core.vba.buttonMacros() : void 0,
      hasVbaEdits: () => core.vba.hasProjectChanges,
      runAssignedMacro: (name) => {
        let book = core.workbook, sheet = core.activeSheet;
        return !canEditNow(core) || core.collab.wanted || !commitPending(core) ? false : book === core.workbook && sheet === core.activeSheet && canEditNow(core) && !core.collab.wanted && core.vba.runAssignedMacro(name);
      },
      workbook: () => core.workbook,
      activeSheet: () => core.activeSheet,
      setActiveSheet: (index) => core.setActiveSheet(index),
      selection: core.selection,
      readOnly: () => core.readOnly,
      t: translator(() => core.locale),
      commands: core.commands,
      dialogs: core.dialogs,
      grid: () => core.gridController,
      attachGrid: (grid) => {
        core.gridController = grid, core.requestRender();
      },
      onModelChange: (listener) => (core.modelListeners.add(listener), () => {
        core.modelListeners.delete(listener);
      }),
      requestRender: () => core.requestRender(),
      toast: (message, kind) => core.shell?.toast(message, kind),
      emit: (type, detail) => {
        if (type === "selection-change") {
          let key = JSON.stringify(detail);
          if (key === core.lastSelection) return true;
          core.lastSelection = key;
        }
        if (type === "validation-error") {
          let message = detail.message;
          core.editError = {
            message: typeof message == "string" ? message : "",
            text: editBridge(core.ctx).state().text
          }, core.requestRender();
        }
        return emitEvent(core.host, type, detail);
      },
      authorName: () => core.authorName,
      validateReplace: () => core.validateReplace,
      dataSources: () => core.customizationInput?.dataSources,
      locale: () => core.locale,
      collaborationActive: () => core.collab.active,
      history: () => core.collab.history() ?? core.session,
      isCollaborating: () => core.collab.busy,
      remoteSelections: () => core.collab.remoteSelections(),
      onRemoteSelectionsChange: (listener) => core.collab.onRemoteChange(listener)
    };
  }
  /** Debounced refresh of the ribbon, title bar and status bar. */
  requestRender() {
    this.renderQueued || (this.renderQueued = true, queueMicrotask(() => {
      this.renderQueued = false, this.shell?.render(), this.#reportZoom(), this.host.dispatchEvent(new CustomEvent("editor-state-change"));
    }));
  }
  /** The zoom of the shown sheet, in percent: the grid's own when it is mounted. */
  get zoom() {
    return this.gridController?.zoom() ?? this.workbook?.sheets[this.activeSheet]?.view?.zoom ?? 100;
  }
  /** Announces `zoom-change` once per change of the shown zoom (a zoom command, a sheet switch, a load). */
  #reportZoom() {
    if (!this.workbook) return;
    let zoom = this.zoom;
    zoom !== this.#reportedZoom && (this.#reportedZoom = zoom, emit(this.host, "zoom-change", { zoom, sheet: this.activeSheet }));
  }
  notifyModel(change) {
    for (let listener of [...this.modelListeners])
      try {
        listener(change);
      } catch (error) {
        console.error(error);
      }
    try {
      this.gridController?.invalidate();
    } catch {
    }
    this.requestRender();
  }
  /**
   * Replaces the workbook (load, new, template, property), with a fresh edit session. The
   * calculation the workbook asks for on open runs first, unless the caller already ran it
   * (`calculate` false: a file opened through the workbook worker). With `sameFile` the workbook is
   * an edited copy of the open one: what belongs to the file stays, it has unsaved changes, and the
   * grid keeps its scroll position.
   */
  setWorkbook(workbook, { calculate = true, sameFile = false } = {}) {
    this.vba.document(), this.loading = false, sameFile || this.recovery?.reset(), this.collab.suspend() && !this.collab.wanted && this.shell?.toast(this.ctx.t("Sharing stopped because another workbook was opened.")), sameFile || (this.fileGeneration++, this.savePassword = void 0, this.openedEncrypted = false, this.fileStorage = void 0, this.setFileReadOnly(false)), this.stopSession?.(), this.stopSession = void 0, this.workbook = workbook;
    let pending2 = workbook && calculate && needsCalculationOnOpen(workbook) ? prepareWorkbookFormulas(workbook) : void 0, calculationStopped = false;
    if (workbook && calculate && !pending2 && (calculationStopped = this.calculateInitialWorkbook(workbook)), this.session = workbook ? this.createSession(workbook) : void 0, this.stopSession = this.session?.onChange((change) => this.onSessionChange(change)), this.calcPreparation.start(pending2 ? void 0 : this.session), pending2 && workbook) {
      let session = this.session;
      pending2.then(() => {
        this.workbook !== workbook || this.session !== session || (this.dirty.dirty && session ? session.calculateNow({ full: true }) : this.calculateInitialWorkbook(workbook), this.calcPreparation.start(session), this.notifyModel({ kind: "load" }));
      });
    }
    let sheets = workbook?.sheets.length ?? 0, preferred = workbook?.activeSheet ?? 0;
    if (this.activeSheet = Math.min(Math.max(0, preferred), Math.max(0, sheets - 1)), workbook?.sheets[this.activeSheet]?.state !== "visible") {
      let visible = workbook?.sheets.findIndex((sheet) => sheet.state === "visible") ?? -1;
      visible >= 0 && (this.activeSheet = visible);
    }
    this.lastSelection = "", this.selectionSheet = void 0, this.shownSheet = workbook?.sheets[this.activeSheet], this.moduleSheets = workbook?.sheets.slice() ?? [];
    let descriptor = workbook?.vba;
    if (descriptor?.hasProject || descriptor?.suspicious) {
      let parts = workbook?.source?.parts;
      this.vba.document(
        {
          suspicious: !parts || !descriptor.trusted || descriptor.suspicious,
          read: async () => {
            let { readVbaProjectParts } = await import('ooxml-core/vba'), read = parts && await readVbaProjectParts(parts);
            return read && read.status !== "none" ? read : {
              status: "untrusted",
              suspicion: descriptor.suspicion,
              message: "The workbook VBA project cannot be resolved."
            };
          }
        },
        true
      );
    }
    return this.selection.set(initialSelection(this.activeSheet, workbook)), this.selectionSheet = this.shownSheet, this.selectionAddress = selectionRef(this.selection.get()), this.dirty.set(sameFile), this.notifyModel({ kind: "load", keepScroll: sameFile }), this.webfonts.shown(workbook), this.collab.resume(), calculationStopped;
  }
  /** Calculates a freshly opened workbook; true when the time or work limit stopped it. */
  calculateInitialWorkbook(workbook) {
    try {
      return calculateOnOpen(
        workbook,
        this.imageProvider ? {
          providers: this.calculationProviders,
          timeLimitMs: DEFAULT_OPEN_LIMITS.pageMs,
          workCap: DEFAULT_OPEN_LIMITS.pageWorkCap
        } : {}
      ).stopped !== void 0;
    } catch (error) {
      return console.error(error), false;
    }
  }
  createSession(workbook) {
    try {
      return createEditSession(workbook, {
        defaultSheetBase: sheetBaseName(this.ctx.t),
        autoRowHeight: !0,
        calcOptions: { providers: this.calculationProviders },
        measureText: (text3, font) => this.measureText(text3, font)
      });
    } catch (error) {
      console.warn("xlsx-editor: the workbook could not be opened for editing", error);
      return;
    }
  }
  onSessionChange(change) {
    if (change.viewOnly) {
      this.notifyModel(change);
      return;
    }
    let workbook = this.workbook;
    if (workbook && (change.kind === "remote" || change.kind === "undo" || change.kind === "redo" || (change.kind === "sheets" || change.structural) && (this.moduleSheets.length !== workbook.sheets.length || this.moduleSheets.some((sheet, i) => sheet !== workbook.sheets[i]))) && (this.moduleSheets = workbook.sheets.slice(), this.vba.syncWorksheets()), workbook && this.followShownSheet(workbook), workbook && !change.external && !change.deferredCalculation) {
      if (change.kind === "batch")
        for (let target52 of change.batchCells ?? []) {
          let sheet = workbook.sheets[target52.sheet];
          sheet && this.vba.worksheetEvent({ kind: "Change", sheet, areas: target52.ranges });
        }
      else if (change.kind === "cells" && change.sheet !== void 0 && change.ranges?.length) {
        let sheet = workbook.sheets[change.sheet];
        sheet && this.vba.worksheetEvent({ kind: "Change", sheet, areas: change.ranges });
      }
    }
    this.revision++, this.dirty.set(true), workbook && emit(this.host, "workbook-change", { workbook }), this.notifyModel(change), workbook && this.webfonts.refresh(workbook);
  }
  setActiveSheet(index, force = false) {
    let sheet = this.workbook?.sheets[index];
    if (!sheet || index === this.activeSheet && !force || this.gridController?.isEditing() && !this.gridController.commitEdit()) return;
    let previous = this.shownSheet;
    this.activeSheet = index, this.workbook && (this.workbook.activeSheet = index), this.shownSheet = sheet, this.selection.set(this.sheetSelections.restore(index, this.workbook)), previous !== sheet && (previous && this.vba.worksheetEvent({ kind: "Deactivate", sheet: previous }), this.vba.worksheetEvent({ kind: "Activate", sheet })), emit(this.host, "sheet-change", { index, name: sheet.name }), this.notifyModel({ kind: "sheet", sheet: index });
  }
  /**
   * After an edit that inserted, moved or deleted sheets: keep showing the same worksheet at its
   * new index, or, when it was deleted, switch to the nearest visible sheet (always announcing
   * `sheet-change` and restoring that sheet's selection, even when the index is unchanged).
   */
  followShownSheet(workbook) {
    let shown3 = this.shownSheet;
    if (workbook.sheets[this.activeSheet] === shown3 && shown3) return;
    let moved = shown3 ? workbook.sheets.indexOf(shown3) : -1;
    if (moved >= 0 && shown3) {
      this.activeSheet = moved, workbook.activeSheet = moved, this.selection.set({ ...this.selection.get(), sheet: moved }), emit(this.host, "sheet-change", { index: moved, name: shown3.name });
      return;
    }
    let sheets = workbook.sheets, from = Math.min(this.activeSheet, Math.max(0, sheets.length - 1)), after = sheets.findIndex((sheet, i) => i >= from && sheet.state === "visible"), any = sheets.findIndex((sheet) => sheet.state === "visible"), next = after >= 0 ? after : any >= 0 ? any : 0;
    sheets[next] ? this.setActiveSheet(next, true) : this.shownSheet = void 0;
  }
  /** Text width for the core's automatic row heights, from the grid's canvas measurer. */
  measureText(text3, font) {
    let grid = this.gridController;
    if (!grid) return approximateMeasure(text3, font);
    let css2 = `${font.italic ? "italic " : ""}${font.bold ? "bold " : ""}${font.sizePx}px ${workbookFontFamily(font.family)}`;
    return grid.measureText(text3, css2);
  }
  /** Iterative calculation as the workbook stores it (`calcPr iterate`); undefined when off. */
  get iteration() {
    let iterate = this.workbook?.iterate;
    return iterate ? { count: iterate.count, delta: iterate.delta } : void 0;
  }
  /**
   * Turns iterative calculation on (with its maximum iterations and maximum change) or off
   * (`undefined`) and recalculates, so circular references settle or are reported again. The core
   * session has no undoable setter for this yet, so it is not an undo step; it marks the workbook
   * as changed so it is saved.
   */
  setIterativeCalculation(next) {
    let workbook = this.workbook;
    if (!workbook || this.readOnly) return;
    let clean = next ? {
      count: Math.min(32767, Math.max(1, Math.round(Number(next.count)) || 100)),
      delta: Number.isFinite(Number(next.delta)) && Number(next.delta) >= 0 ? Number(next.delta) : 1e-3
    } : void 0, current = workbook.iterate;
    clean?.count === current?.count && clean?.delta === current?.delta || (clean ? workbook.iterate = clean : delete workbook.iterate, this.session?.calculateNow(), this.revision++, this.dirty.set(true), this.notifyModel({ kind: "calculation" }));
  }
  /** Switches automatic or manual calculation on the live session (one undo step, saved). */
  setCalculation(mode) {
    mode !== this.calculation && this.session?.setCalcMode(mode === "manual" ? "manual" : "auto");
  }
  setLocale(value) {
    let next = normalizeEditorLocale(value);
    next !== this.locale && (this.locale = next, this.relocalize(), !(next === "en" || STRINGS[next] !== STRINGS.en) && loadEditorStrings(next).then(
      () => {
        this.locale === next && this.relocalize();
      },
      () => {
      }
    ));
  }
  relocalize() {
    this.shell?.relocalize(), this.notifyModel({ kind: "locale" });
  }
  /** True for a command the host hid: `hiddenActions`, or a disabled capability's. */
  isHidden(id) {
    return this.hiddenActions.includes(id) || this.customization.commands.has(id) || this.customization.hiddenHelp.has(id);
  }
  /** Replaces the customisation; false when it is the same object. */
  setCustomization(value) {
    return value === this.customizationInput ? false : (this.customizationInput = value, this.customization = resolveExcelCustomization(value), this.#applyReadOnly(), this.requestRender(), true);
  }
  /** The host's switch, as the host set it (the `read-only` attribute reflects it). */
  get hostReadOnly() {
    return this.#hostReadOnly;
  }
  /** The host's switch. Turning it off never lifts a `viewer` role or `capabilities.edit`. */
  setReadOnly(readOnly) {
    return this.#hostReadOnly = readOnly, this.#applyReadOnly();
  }
  /** Set while the open file is read-only (a cloud file the user cannot edit); the stricter wins. */
  setFileReadOnly(locked2) {
    return this.#fileReadOnly = locked2, this.#applyReadOnly();
  }
  /** Set by sharing while the role is `viewer`; independent of the host's switch. */
  setRoleReadOnly(locked2) {
    return this.#roleReadOnly = locked2, this.#applyReadOnly();
  }
  #applyReadOnly() {
    let readOnly = this.#hostReadOnly || this.#roleReadOnly || this.#fileReadOnly || !this.customization.canEdit, changed = readOnly !== this.readOnly;
    return !changed && this.#hostReadOnly === this.#reportedHost ? false : (this.#reportedHost = this.#hostReadOnly, this.readOnly = readOnly, changed && (readOnly && this.gridController?.isEditing() && this.gridController.cancelEdit(), this.notifyModel({ kind: "readonly", readOnly })), emit(this.host, "readonly-change", {
      readOnly,
      locked: this.#roleReadOnly,
      hostReadOnly: this.#hostReadOnly
    }), changed && emit(this.host, "mode-change", {
      mode: readOnly ? "view" : "edit",
      locked: this.#roleReadOnly
    }), changed);
  }
};
var COMMANDS = {
  undo: "edit.undo",
  redo: "edit.redo",
  bold: "home.bold",
  italic: "home.italic",
  underline: "home.underline",
  fontFamily: "home.font-name",
  fontSize: "home.font-size",
  alignment: "home.align-left",
  numberFormat: "home.number-format"
}, WORKFLOWS = {
  openShareDialog: "onOpenShareDialog",
  settings: "onOpenSettings",
  formatCells: "onOpenFormatCells",
  findReplace: "onOpenFindReplace",
  insertFunction: "onOpenInsertFunction"
}, HOST_CALLBACKS = {
  validationAlert: "onOpenValidationAlert",
  contextMenu: "onContextMenu"
};
var ok = Object.freeze({ available: true });
function spreadsheetBlockAvailability(core) {
  let connected = core.host.isConnected, ready = !!(connected && core.session && !core.loading), protectedSheet = () => sheetLocked(core.ctx, "formatCells"), why = (hidden, editing16, last) => ready ? hidden ? "hidden" : editing16 && core.readOnly ? "read-only" : editing16 && last === "unavailable" && protectedSheet() ? "protected" : last : "not-ready", state = (available, reason2) => available ? ok : { available: false, reason: reason2() }, command = (id, last = "unavailable") => {
    let name = COMMANDS[id];
    return state(core.commands.isEnabled(name), () => why(core.isHidden(name), true, last));
  }, editable = canEditNow(core), result = {
    undo: command("undo", "nothing-to-undo"),
    redo: command("redo", "nothing-to-redo"),
    bold: command("bold"),
    italic: command("italic"),
    underline: command("underline"),
    fontFamily: command("fontFamily"),
    fontSize: command("fontSize"),
    alignment: command("alignment"),
    numberFormat: command("numberFormat"),
    find: state(ready, () => "not-ready"),
    replace: state(editable, () => why(false, true, "unavailable")),
    insertFunctionCall: state(editable, () => why(false, true, "unavailable")),
    applyFormatCells: state(editable && !protectedSheet(), () => why(false, true, "protected"))
  };
  for (let [id, name] of Object.entries(WORKFLOWS))
    result[id] = state(
      workflowAvailable(core, name),
      () => connected ? core.surfaceActions[name] ? why(false, true, "unavailable") : "no-host-action" : "not-ready"
    );
  for (let [id, name] of Object.entries(HOST_CALLBACKS))
    result[id] = state(
      !!(connected && core.surfaceActions[name]),
      () => connected ? "no-host-action" : "not-ready"
    );
  return result;
}

// src/xlsx/building-blocks.ts
var LABELS = [
  "Bold",
  "Italic",
  "Underline",
  "Undo",
  "Redo",
  "Formula Bar",
  "Name Box",
  "Sheet",
  "Font",
  "Font Size",
  "Number Format",
  "Align Left",
  "Center",
  "Align Right"
], ALIGNMENTS2 = [
  { value: "left", label: "Align Left" },
  { value: "center", label: "Center" },
  { value: "right", label: "Align Right" }
];
function spreadsheetToolbarProps(core) {
  let ctx = core.ctx, selection = core.selection.get(), bridge = editBridge(ctx), draft = bridge.state(), onFormulaInput = (text3, caret = text3.length) => !core.host.isConnected || !core.session || core.readOnly || core.loading || !bridge.state().editing && !bridge.begin({ text: text3, caret, mode: "edit", source: "bar" }) ? false : (bridge.update(text3, caret, "bar"), core.requestRender(), true), commit = () => commitPending(core), run = async (id, arg) => core.loading || !commit() ? false : core.commands.run(id, arg), canEdit = canEditNow(core), hostAction = (name) => ({
    enabled: workflowAvailable(core, name),
    run: async () => openWorkflow(core, name)
  }), share = hostAction("onOpenShareDialog"), settings = hostAction("onOpenSettings"), formatCells = hostAction("onOpenFormatCells"), findReplace = hostAction("onOpenFindReplace"), insertFunction = hostAction("onOpenInsertFunction"), find = findOperations(core), insertOps = insertFunctionOperations(core), formatOps = formatCellsOperations(core), canUndo = core.commands.isEnabled("edit.undo"), canRedo = core.commands.isEnabled("edit.redo");
  return {
    enabled: {
      bold: core.commands.isEnabled("home.bold"),
      italic: core.commands.isEnabled("home.italic"),
      underline: core.commands.isEnabled("home.underline"),
      fontFamily: core.commands.isEnabled("home.font-name"),
      fontSize: core.commands.isEnabled("home.font-size"),
      alignment: core.commands.isEnabled("home.align-left"),
      numberFormat: core.commands.isEnabled("home.number-format"),
      undo: canUndo,
      redo: canRedo,
      openShareDialog: share.enabled,
      settings: settings.enabled,
      formatCells: formatCells.enabled,
      findReplace: findReplace.enabled,
      insertFunction: insertFunction.enabled,
      /** The host owns the validation alert; false means a refused edit just stays open (Retry). */
      validationAlert: !!(core.host.isConnected && core.surfaceActions.onOpenValidationAlert),
      /** The host replaces the native context menus (`onContextMenu`). */
      contextMenu: !!(core.host.isConnected && core.surfaceActions.onContextMenu),
      /** Finding needs no edit rights and no host callback. */
      find: !!(core.host.isConnected && core.session && !core.loading),
      replace: find.canReplace(),
      applyFormatCells: formatOps.canApply(),
      insertFunctionCall: insertOps.canInsert()
    },
    /**
     * The same actions as `enabled`, with the reason each one cannot run now (`not-ready`,
     * `read-only`, `protected`, `hidden`, `nothing-to-undo`, `no-host-action`, ...): codes, not
     * text, so a host shows its own message in its own language.
     */
    availability: spreadsheetBlockAvailability(core),
    /**
     * The operations behind Format Cells, Find and Replace and Insert Function, usable without
     * the matching `onOpen...` callback. Each re-reads read-only state, protection and the
     * pending cell edit when it runs.
     */
    workflows: { formatCells: formatOps, find, insertFunction: insertOps },
    /**
     * The entries of a context menu as data, with an `execute(id)` that re-checks the item when
     * it runs. `sheet` is the tab a `tab` menu is for. Entries whose command is not available in
     * surface mode are listed with `enabled: false`.
     */
    contextMenu: (menu2, sheet = core.activeSheet) => {
      let input = { kind: menu2, sheet };
      return contextMenuModel(ctx, input, () => menuEntries(ctx, input));
    },
    ...selectionFormatting(core.workbook, core.activeSheet, selection.ranges),
    labels: Object.fromEntries(LABELS.map((label) => [label, ctx.t(label)])),
    /** The choices a font, size, alignment or number format control can offer. */
    options: {
      fontFamilies: [...FONT_NAMES],
      fontSizes: [...FONT_SIZES],
      alignments: ALIGNMENTS2.map((a) => ({ value: a.value, label: ctx.t(a.label) })),
      numberFormats: numberFormatOptions(ctx)
    },
    canEdit,
    /** Unsaved changes since the last load, save or `markClean()`. */
    dirty: core.dirty.dirty,
    /** Sharing state: whether a room is joined, who is in it and how the connection is. */
    collaboration: core.collab.state(),
    /** The validation message of the cell edit in progress, or null. Cleared as the draft changes. */
    editError: core.editError?.message ?? null,
    selection: selectionRef(selection),
    activeCell: activeRef(selection),
    activeSheet: core.activeSheet,
    editing: draft.editing,
    editMode: draft.mode,
    formulaCaret: draft.caret,
    sheets: core.workbook?.sheets.map((sheet, index) => ({
      name: sheet.name,
      index,
      state: sheet.state
    })) ?? [],
    canUndo,
    canRedo,
    formula: draft.editing ? draft.text : core.workbook ? cellInputText(core.workbook, core.activeSheet, selection.active.row, selection.active.col) : "",
    onBold: () => run("home.bold"),
    onItalic: () => run("home.italic"),
    onUnderline: () => run("home.underline"),
    onFontFamilyChange: (family) => run("home.font-name", family),
    onFontSizeChange: (size) => run("home.font-size", size),
    onNumberFormatChange: (format2) => run("home.number-format", format2),
    onAlignmentChange: async (alignment) => core.loading || !commit() || !core.commands.isEnabled("home.align-left") ? false : (style(ctx, { alignment: { horizontal: alignment } }), core.requestRender(), true),
    onUndo: () => run("edit.undo"),
    onRedo: () => run("edit.redo"),
    onOpenShareDialog: share.run,
    onOpenSettings: settings.run,
    onOpenFormatCells: formatCells.run,
    onOpenFindReplace: findReplace.run,
    onOpenInsertFunction: insertFunction.run,
    onSelect: (ref) => commit() ? (core.host.select(ref), true) : false,
    onSheetChange: (index) => commit() ? (core.setActiveSheet(index), true) : false,
    onFormulaInput,
    onFormulaChange: (text3) => onFormulaInput(text3) && bridge.commit("none"),
    onCancelEdit: () => {
      bridge.cancel(), core.requestRender(), ctx.grid()?.focus();
    },
    commitEdit: commit
  };
}
var HTMLElementBase = typeof HTMLElement > "u" ? class {
} : HTMLElement, XlsxEditorApi = class extends HTMLElementBase {
  /** Package limits for subsequent XLSX loads. Omitted fields use the core defaults. */
  get limits() {
    return this.core.limits;
  }
  set limits(value) {
    this.core.limits = value;
  }
  #surfaceOnly = false;
  /** Choose before connecting. This mode mounts only the grid, without application UI. */
  get surfaceOnly() {
    return this.#surfaceOnly;
  }
  set surfaceOnly(value) {
    if (this.shadowRoot && !!value !== this.#surfaceOnly)
      throw new Error("Choose surfaceOnly before mounting the editor.");
    this.#surfaceOnly = !!value;
  }
  getToolbarProps() {
    return spreadsheetToolbarProps(this.core);
  }
  /**
   * Host callbacks that stand in for dialogs when `surfaceOnly` is set. A workflow without a
   * callback is reported as not enabled in `getToolbarProps().enabled`.
   */
  get surfaceActions() {
    return this.core.surfaceActions;
  }
  set surfaceActions(value) {
    this.core.surfaceActions = { ...value ?? {} }, this.core.requestRender();
  }
  /**
   * Host-owned storage. When set, File > Save and Save As hand the saved workbook to
   * `storage.save()` instead of downloading it, and File > Open asks `storage.open()` (when it has
   * one) instead of showing the file picker. The cancelable `file-command` event still fires
   * first; a host that prevents it handles the command itself. Export and Save as CSV still
   * download.
   */
  get storage() {
    return this.core.storage;
  }
  set storage(value) {
    this.core.storage = value ?? void 0;
  }
  /**
   * Webfont fallback for workbook fonts the reader has neither installed nor embedded. Unset (the
   * default): the reader decides with File > Options > Trust Center > "Download fonts that are
   * not installed or embedded", which is off until they turn it on. Set, it is the host's
   * decision and that toggle is shown read-only: `false` is off (no request leaves the page;
   * text uses installed or substitute fonts), `{ baseUrl }` requests the fonts the workbook uses
   * that the bundled Google Fonts catalogue serves (or their metric-compatible clone, such as
   * Carlito for Calibri) from that CSS2 endpoint (`https://fonts.googleapis.com/css2` for Google,
   * or a self-hosted mirror) with one `<link>` in the document head, then the font files it
   * names. Only public catalogue family names are sent, never cell text; an invalid `baseUrl`
   * warns and stays off. Changing it applies to the open workbook.
   */
  get googleFonts() {
    return this.core.webfonts.option;
  }
  set googleFonts(value) {
    this.core.webfonts.option = value ?? void 0, this.core.webfonts.apply();
  }
  /**
   * Font files the host supplies, registered on the page before a loaded workbook is first
   * measured and drawn, so text in a licensed face the device lacks draws (and prints) in that
   * face: `{ family, data, bold?, italic? }` byte entries (the shape `exportDocxPdf` takes),
   * ready `FontFace` objects or `{ family, src }` URL sources the host serves. Changing it
   * removes the faces no longer listed, adds the new ones and lays text out again; the faces
   * leave the page when the editor is removed and return when it is connected again. Nothing is
   * fetched except a URL source the host names. A new array with the same entries is no change.
   */
  get fonts() {
    return this.core.hostFonts.option;
  }
  set fonts(value) {
    this.core.hostFonts.option = value;
  }
  get loading() {
    return this.core.loading;
  }
  subscribeEditorState(listener) {
    return this.addEventListener("editor-state-change", listener), () => this.removeEventListener("editor-state-change", listener);
  }
  core = new EditorCore(this);
  recovery = this.core.recovery = new FileRecovery("xlsx", {
    element: this,
    storage: () => this.core.fileStorage ?? this.storage,
    canRecover: () => !this.core.loading && !this.core.readOnly && !this.core.collab.active && !this.core.openedEncrypted && this.core.savePassword === void 0 && !this.core.customization.commands.has("file.save"),
    dirty: () => this.core.dirty.dirty,
    requiresCopy: () => this.requiresMacroCopy || this.requiresSignatureCopy || this.requiresConversionCopy,
    // Serialize the committed workbook without committing a cell draft or moving focus.
    snapshot: async () => {
      let workbook = this.core.workbook;
      if (!workbook || hasDetachedVbaEdits(workbook)) return;
      let bytes = await excelPackage(this.core, workbook, void 0, true);
      return hasDetachedVbaEdits(workbook) ? void 0 : bytes;
    },
    report: (message, failed) => this.core.shell?.toast(message, failed ? "error" : "info"),
    locale: () => this.core.locale,
    t: (text3) => this.core.ctx.t(text3)
  });
  /** Set by the shell once connected. */
  chrome;
  /** Set by the shell once connected: opens the Share dialog. */
  openShare;
  /** Set by the shell once connected: leaves the File backstage. */
  closeBackstage;
  /** Opens .xlsx, .xlsm, .xltx, .xls or .csv bytes; `fileName` helps detection and names the file. */
  async load(bytes, fileName) {
    await loadInto(this.core, bytes, fileName, this.chrome);
  }
  /**
   * Shows `bytes`, an edited copy of the open workbook, as a change of it (see
   * `ReplaceableContent`): the file keeps its name, storage and recovery data, the active sheet,
   * selection and scroll position stay, and the workbook is left dirty. The undo history starts
   * afresh.
   */
  async replaceContent(bytes) {
    await replaceInto(this.core, bytes, this.chrome);
  }
  /**
   * Opens a file a host got from a `CloudFileProvider` (its own picker or a start page), exactly as
   * File > Open > OneDrive does: the discard confirmation when there are unsaved changes, the file's
   * name, read-only when `file.canEdit` is false, and Save and Save As routed to `file.storage`.
   * Resolves once open (or when the user declines to discard); rejects when the load fails.
   */
  async openCloudFile(file) {
    await openCloudFile(this.core, file, this.chrome, () => this.closeBackstage?.());
  }
  /** Recalculates the workbook, for example after a host image provider finishes loading. */
  calculateNow() {
    this.core.session?.calculateNow({ full: true });
  }
  /** Starts a blank workbook named Book1.xlsx. */
  newWorkbook() {
    newInto(this.core, this.chrome);
  }
  /** The workbook as .xlsx bytes (or the active sheet as CSV). Does not clear `dirty`. */
  saveBytes(format2 = "xlsx") {
    return saveBytes(this.core, format2);
  }
  /** Hosts must keep the original when the writer cannot carry its macros. */
  get requiresMacroCopy() {
    return requiresMacroCopy(this.core.workbook);
  }
  get requiresConversionCopy() {
    return requiresConversionCopy(this.core.workbook);
  }
  get requiresSignatureCopy() {
    return requiresSignatureCopy(this.core);
  }
  get requiresRecoveryCopy() {
    return this.recovery.requiresCopy;
  }
  get macroSaveExtension() {
    return this.core.vba.savedExtension;
  }
  /** Hosts persisting raw bytes should not replace an encrypted original until a save password is set. */
  get requiresSavePassword() {
    return this.core.openedEncrypted && this.core.savePassword === void 0;
  }
  /** The workbook as an .xlsx Blob. Does not clear `dirty`; call `markClean()` after persisting. */
  save() {
    return saveBlob(this.core);
  }
  /** Download a separate copy. The active document and its recovery state stay open. */
  async download(name) {
    await downloadWorkbook(this.core, this.chrome, name);
  }
  /** Clears the unsaved-changes flag (after the host persisted the bytes). */
  markClean() {
    this.recovery.saved(), this.core.dirty.set(false), this.chrome?.setSaveState("saved");
  }
  /** Commits an in-progress cell edit before a host navigates or persists. False means validation blocked it. */
  commitEdit() {
    let grid = this.core.ctx.grid();
    return !grid?.isEditing() || grid.commitEdit();
  }
  /** Selects `B2`, `B2:C5`, `A:A`, `B2:C5,E1` or `'Sheet 2'!A1` and scrolls it into view. */
  select(ref) {
    if (!this.commitEdit()) throw new Error("The current cell edit failed validation.");
    let parsed = parseSelectionRef(ref, this.core.workbook);
    if (!parsed) throw new Error(`Not a cell reference: ${ref}`);
    parsed.sheet !== void 0 && this.core.setActiveSheet(parsed.sheet);
    let first = parsed.ranges[0];
    this.core.selection.set({
      sheet: this.core.activeSheet,
      active: { ...first.start },
      anchor: { ...first.start },
      ranges: parsed.ranges
    }), this.core.ctx.grid()?.scrollTo(first.start);
  }
  /** The selection as A1 text (`B2:C5`, several ranges joined by commas). */
  getSelection() {
    return selectionRef(this.core.selection.get());
  }
  setActiveSheet(index) {
    this.core.setActiveSheet(index);
  }
  /**
   * Shares the open workbook in a room (see `XlsxCollaborationOptions`). Resolves once joined;
   * the room's workbook replaces this one when the room already has one. Rejects when sharing is
   * already active or no workbook is open.
   */
  startCollaboration(options) {
    return this.core.collab.start(options);
  }
  /** Leaves the room (and clears `collaboration`). The workbook stays as it is. */
  stopCollaboration() {
    this.core.collab.stop();
  }
  /** Restarts the connection, keeping the shared workbook and changes made offline. */
  reconnectCollaboration() {
    this.core.collab.reconnect();
  }
  /** Who is in the room and how the connection is. */
  get collaborationState() {
    return this.core.collab.state();
  }
  /**
   * Opens the Share dialog, where the user starts, joins or stops sharing, copies the invitation
   * link and sees who is in the room. Without application UI (`surfaceOnly`) it calls the host's
   * `onOpenShareDialog` instead, and does nothing when there is none (`getToolbarProps().enabled.openShareDialog` tells which).
   */
  share() {
    this.surfaceOnly ? this.getToolbarProps().onOpenShareDialog() : this.openShare?.();
  }
  /** Undo the last edit; while shared, only this window's edits are undone. */
  undo() {
    this.core.commands.run("edit.undo");
  }
  redo() {
    this.core.commands.run("edit.redo");
  }
  /** Whether `undo()` would undo something now (false while read-only, loading or with no history). */
  canUndo() {
    return this.core.commands.isEnabled("edit.undo");
  }
  canRedo() {
    return this.core.commands.isEnabled("edit.redo");
  }
  /**
   * The zoom of the shown sheet in percent (100 when no workbook is open). Setting it clamps to 10
   * to 400, as View > Zoom does, and is saved with the sheet; it is not an undo step. Each change
   * fires `zoom-change`.
   */
  get zoom() {
    return this.core.zoom;
  }
  set zoom(percent) {
    !Number.isFinite(percent) || !this.core.workbook || setZoom(this.core.ctx, percent);
  }
  focusGrid() {
    let grid = this.core.ctx.grid();
    grid ? grid.focus() : this.shadowRoot?.querySelector('[part~="grid"]')?.focus();
  }
  /**
   * Runs an editor command by its id (`home.merge-center`, `cells.insert-rows`,
   * `view.freeze-panes`, `sheet.rename`, ...), as the ribbon does, for hosts that draw their own
   * toolbar: the cell edit in progress is committed first, and a command that is unknown, hidden
   * or disabled now does nothing. Resolves true when the command ran.
   */
  async runCommand(id, arg) {
    return this.core.loading || !this.commandState(id).available || !commitPending(this.core) ? false : this.core.commands.run(id, arg);
  }
  /** Whether a command exists, can run now and is checked, read at the moment of the call. */
  commandState(id) {
    let command = this.core.commands.get(id);
    if (!command || this.core.isHidden(id)) return { available: false, enabled: false, checked: false };
    let checked = false;
    try {
      checked = command.checked?.(this.core.ctx) === !0;
    } catch {
      checked = false;
    }
    return { available: true, enabled: !this.core.loading && this.core.commands.isEnabled(id), checked };
  }
  /**
   * Adds a sheet after the shown one and shows it, as the sheet tabs' + button does (Insert Sheet,
   * `sheet.insert`, puts it before). One undo step. Returns its index, or -1 when the workbook
   * cannot take a sheet now (read-only, loading, structure protected).
   */
  addSheet() {
    let ctx = this.core.ctx, session = ctx.session();
    if (!session || ctx.readOnly() || this.core.loading || session.workbook.structureLocked || !commitPending(this.core)) return -1;
    let index = session.addSheet(nextSheetName(session.workbook, sheetBaseName(ctx.t)), ctx.activeSheet() + 1);
    return ctx.setActiveSheet(index), index;
  }
};
function buildSurface(core) {
  let root = core.host.shadowRoot ?? core.host.attachShadow({ mode: "open" }), style2 = core.host.ownerDocument.createElement("style");
  style2.textContent = editorStyleText;
  let frame = core.host.ownerDocument.createElement("section");
  frame.className = "xve-frame";
  let grid = core.host.ownerDocument.createElement("div");
  grid.className = "xve-grid-host", grid.setAttribute("part", "grid"), frame.append(grid), root.replaceChildren(style2, frame), core.commands.registerAll([...fontCommands(), ...alignmentCommands(), ...numberCommands()]), routeValidationAlerts(core.ctx, () => core.surfaceActions.onOpenValidationAlert);
  let dispose = mountGrid(core.ctx, grid);
  return core.shell = {
    render: () => core.ctx.grid()?.invalidate(),
    relocalize: () => core.ctx.grid()?.invalidate(),
    toast: () => {
    }
  }, dispose;
}

// src/xlsx/component.ts
var XlsxEditorElement = class extends XlsxEditorApi {
  static get observedAttributes() {
    return XLSX_EDITOR_ATTRIBUTES;
  }
  shell;
  disposeSurface;
  addIns = [];
  stopAddIns;
  leaving;
  connectedCallback() {
    if (clearTimeout(this.leaving), this.leaving = void 0, this.core.collab.resume(), installOfficeUiThemeFor(this), this.core.webfonts.connect(), this.core.hostFonts.resume(), this.surfaceOnly) {
      this.disposeSurface ??= buildSurface(this.core), this.core.requestRender();
      return;
    }
    let firstMount = !this.shell;
    this.shell || (this.shell = buildShell(this.core), this.chrome = this.shell.chrome, this.openShare = () => this.shell?.share.open(), this.closeBackstage = () => this.shell?.backstage.close(), this.addIns.length && this.shell.ribbon.setAddIns(this.addIns)), this.shell.ribbon.connect(), this.core.vba.mount(), this.stopAddIns = watchExcelAddIns(this.core.ctx), this.recovery.connect(), firstMount && this.core.requestRender();
  }
  /**
   * Applies the attribute as it is now: a change made inside another element reaction is reported
   * late, after newer writes, and its own value would undo them.
   */
  attributeChangedCallback(name) {
    isXlsxEditorAttribute(name) && applyAttribute(this, name, this.getAttribute(name));
  }
  disconnectedCallback() {
    this.recovery.disconnect(), this.stopAddIns?.(), this.core.webfonts.disconnect(), this.shell?.backstage.destroy(), this.shell?.ribbon.disconnect(), closeContextMenu(this.core.ctx), this.core.ctx.grid()?.closePopups?.(), this.disposeSurface && (this.disposeSurface(), this.disposeSurface = void 0), releaseDetachedStyles(this), this.leaving ??= setTimeout(() => {
      this.leaving = void 0, !this.isConnected && (this.core.vba.dispose(), this.core.collab.park(), this.core.hostFonts.park());
    });
  }
  /** Interface language: `en`, `fr`, `de`, `es`, `zh-CN` (any tag mapping to one). */
  get locale() {
    return this.core.locale;
  }
  set locale(value) {
    this.core.setLocale(value), reflectAttribute(this, "locale", this.core.locale);
  }
  get readOnly() {
    return this.core.readOnly;
  }
  /** True when the workbook cannot be edited: this switch, a `viewer` role or `capabilities.edit` off. */
  set readOnly(value) {
    this.core.setReadOnly(!!value), reflectAttribute(this, "read-only", this.core.hostReadOnly);
  }
  /**
   * `edit` or `view`, Excel's Editing / Viewing switch. Setting it sets the host's `readOnly`
   * switch, so `view` always applies and `edit` stays `view` while a `viewer` role, a read-only
   * file or `capabilities.edit` holds the workbook. Each effective change fires `mode-change`.
   */
  get mode() {
    return this.readOnly ? "view" : "edit";
  }
  set mode(mode) {
    this.readOnly = mode === "view";
  }
  /**
   * The host customisation (`ExcelCustomization`): `capabilities`, `ribbon.hiddenTabs`,
   * `backstage.extraPages` and `contextMenu.extraCommands`. Applied when the object identity changes, so keep it stable;
   * `null` restores the defaults.
   */
  get customization() {
    return this.core.customizationInput;
  }
  set customization(value) {
    this.core.setCustomization(value ?? null) && (this.shell?.ribbon.applyHiddenTabs(), this.shell?.backstage.applyCustomization());
  }
  /**
   * Cloud places (OneDrive, or a host's own) File > Open offers next to "This device". A workbook
   * opened from one saves back to its file through the provider's storage until another
   * workbook is shown. Empty (the default) keeps File > Open as it was.
   */
  get fileProviders() {
    return this.core.fileProviders;
  }
  set fileProviders(value) {
    this.core.fileProviders = value ?? [], this.shell?.backstage.applyCustomization();
  }
  /** Host provider for IMAGE formulas. Unset by default. Changes apply on the next calculation. */
  get imageProvider() {
    return this.core.imageProvider;
  }
  set imageProvider(value) {
    this.core.imageProvider = value;
  }
  /** Shown in the title bar and used by Save and Download. Default `Book1.xlsx`. */
  get fileName() {
    return this.core.fileName;
  }
  set fileName(value) {
    this.core.fileName = value || DEFAULT_FILE_NAME, this.chrome?.fileNameChanged(), reflectAttribute(this, "file-name", this.core.fileName);
  }
  /** Author recorded on new comments. Default `Author`. */
  get authorName() {
    return this.core.authorName;
  }
  set authorName(value) {
    this.core.authorName = value || DEFAULT_AUTHOR_NAME, reflectAttribute(this, "author-name", this.core.authorName);
  }
  /**
   * Check data validation when Replace and Replace All (the Find and Replace dialog and the
   * `workflows.find` operations) write a value, and leave cells it refuses unchanged. Default
   * false: like Excel, Replace does not apply data validation. A call can override it.
   */
  get validateReplace() {
    return this.core.validateReplace;
  }
  set validateReplace(value) {
    this.core.validateReplace = value === true;
  }
  /** `light`, `dark` or `auto` (default, inherits the Office scope and system appearance). */
  get theme() {
    return this.core.theme;
  }
  set theme(value) {
    let previous = this.core.theme;
    this.core.theme = normalizeThemeMode(value), reflectAttribute(this, "theme", this.core.theme), this.core.theme === "auto" ? previous !== "auto" && this.getAttribute("data-office-theme") === previous && this.removeAttribute("data-office-theme") : this.setAttribute("data-office-theme", this.core.theme);
  }
  get showToolbar() {
    return this.core.showToolbar;
  }
  set showToolbar(value) {
    this.core.showToolbar = value !== false, reflectAttribute(this, "show-toolbar", this.core.showToolbar), this.core.requestRender();
  }
  get showFormulaBar() {
    return this.core.showFormulaBar;
  }
  set showFormulaBar(value) {
    this.core.showFormulaBar = value !== false, reflectAttribute(this, "show-formula-bar", this.core.showFormulaBar), this.core.requestRender();
  }
  /** Token overrides applied inline as `--xve-*` custom properties. */
  get themeColors() {
    return this.core.themeColors;
  }
  set themeColors(value) {
    this.core.themeColors = { ...value ?? {} }, this.core.appliedThemeVars = applyThemeColors(
      this,
      this.core.appliedThemeVars,
      this.core.themeColors
    );
  }
  /** Command ids the ribbon, menus, Tell me and shortcuts leave out. */
  get hiddenActions() {
    return this.core.hiddenActions;
  }
  set hiddenActions(value) {
    this.core.hiddenActions = [...value ?? []], this.core.requestRender();
  }
  /**
   * Tabs a host adds after Excel's own, as an Office add-in does. Each command runs its `run`
   * callback and dispatches `office-ribbon-add-in` (`{ tab, command }`) from the editor.
   */
  get ribbonAddIns() {
    return this.addIns;
  }
  set ribbonAddIns(value) {
    this.addIns = value ?? [], this.shell?.ribbon.setAddIns(this.addIns);
  }
  /** The open workbook model, or null. Assigning one shows it with a fresh undo history. */
  get workbook() {
    return this.core.workbook ?? null;
  }
  set workbook(value) {
    this.core.loadGeneration++, this.core.loading = false, this.core.setWorkbook(value ?? void 0), this.chrome?.setSaveState("saved");
  }
  /** Unsaved changes since the last load, save or `markClean()`. */
  get dirty() {
    return this.core.dirty.dirty;
  }
  /**
   * Shares the open workbook in a room while set: a workbook opened later joins the same room
   * (the room's content wins when it already has a workbook); `null` leaves it. A window joining
   * an existing room still needs a workbook open (`newWorkbook()` is enough).
   */
  get collaboration() {
    return this.core.collab.wanted ?? null;
  }
  set collaboration(value) {
    this.core.collab.want(value ?? void 0);
  }
  get activeSheet() {
    return this.core.activeSheet;
  }
  set activeSheet(index) {
    this.setActiveSheet(index);
  }
}, defineXlsxEditor = definer("xlsx-editor", () => XlsxEditorElement);

export { DEFAULT_AUTHOR_NAME, DEFAULT_FILE_NAME, XLSX_EDITOR_ATTRIBUTES, XlsxEditorElement, defineXlsxEditor };
