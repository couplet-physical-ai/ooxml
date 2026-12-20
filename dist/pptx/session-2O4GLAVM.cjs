'use strict';

var chunkJRDBDVHA_cjs = require('./chunk-JRDBDVHA.cjs');
require('./chunk-ANJCNHMY.cjs');
require('./chunk-WICUYWD3.cjs');
require('./chunk-QEUPLALE.cjs');
require('./chunk-FMUIMOOR.cjs');
require('./chunk-AATKGZ5D.cjs');
require('./chunk-HYGD5VKD.cjs');
var chunkRJOR6XNG_cjs = require('./chunk-RJOR6XNG.cjs');
var chunkRC3VAESC_cjs = require('./chunk-RC3VAESC.cjs');
require('./chunk-XENKDXY6.cjs');
require('./chunk-BI5RL2PV.cjs');
require('./chunk-T7ZAVLEE.cjs');
var chunkYKQC6SDC_cjs = require('./chunk-YKQC6SDC.cjs');
require('./chunk-OS7OGEUG.cjs');
require('./chunk-76RHZUC6.cjs');
require('./chunk-REBRQWZA.cjs');
var chunkTZF262D7_cjs = require('./chunk-TZF262D7.cjs');
require('./chunk-3CBZLIWH.cjs');
require('./chunk-APU4MA52.cjs');
var vba = require('ooxml-core/vba');
var lit = require('lit');
var live_js = require('lit/directives/live.js');
var repeat_js = require('lit/directives/repeat.js');
var styleMap_js = require('lit/directives/style-map.js');
var run = require('ooxml-core/vba/run');

// src/vba/strings/de.ts
var vbaStringsDe = {
  ok: "OK",
  cancel: "Abbrechen",
  close: "Schlie\xDFen",
  abort: "Abbrechen",
  retry: "Wiederholen",
  ignore: "Ignorieren",
  yes: "Ja",
  no: "Nein",
  macrosTitle: "Makro",
  macroName: "Makroname:",
  macroList: "Makros",
  macrosIn: "Makros in:",
  description: "Beschreibung",
  run: "Ausf\xFChren",
  stepInto: "Einzelschritt",
  edit: "Bearbeiten",
  create: "Erstellen",
  delete: "L\xF6schen",
  options: "Optionen...",
  noMacros: "Hier gibt es keine Makros.",
  noDescription: "Keine Beschreibung.",
  stepIntoUnavailable: "Einzelschritt ist nicht verf\xFCgbar: Dieser Editor hat keinen Debugger.",
  macrosDisabled: "Makros sind in diesem Dokument deaktiviert.",
  createNeedsNewName: "Geben Sie einen neuen Makronamen ein, um ein Makro zu erstellen.",
  invalidMacroName: "Makronamen beginnen mit einem Buchstaben und enthalten nur Buchstaben, Ziffern und Unterstriche (h\xF6chstens 255 Zeichen).",
  deleteTitle: "Makro l\xF6schen",
  deleteMessage: "M\xF6chten Sie das Makro {name} l\xF6schen?",
  optionsTitle: "Makrooptionen",
  optionsMacro: "Makroname: {name}",
  shortcutKey: "Tastenkombination:",
  shortcutCtrl: "Strg+",
  shortcutCtrlShift: "Strg+Umschalt+",
  shortcutHint: "Geben Sie einen Buchstaben ein. Ein Gro\xDFbuchstabe f\xFCgt Umschalt hinzu.",
  invalidShortcut: "Die Tastenkombination muss ein einzelner Buchstabe sein.",
  cannotDeleteMacro: "Das Ende dieses Makros ist unklar. \xD6ffnen Sie den VBA-Editor, um es zu entfernen.",
  shortcutInUse: "Ein anderes Makro verwendet bereits diese Tastenkombination.",
  editorTitle: "Visual Basic-Editor",
  editorTitleProject: "Visual Basic-Editor - {project}",
  toolbar: "Standard",
  projectExplorer: "Projekt - {project}",
  projectTree: "Projekt-Explorer",
  showExplorer: "Projekt-Explorer",
  properties: "Eigenschaften - {module}",
  nameProperty: "(Name)",
  invalidModuleName: "Modulnamen beginnen mit einem Buchstaben und enthalten nur Buchstaben, Ziffern und Unterstriche (h\xF6chstens 31 Zeichen).",
  duplicateModuleName: "Der Name {name} wird bereits verwendet.",
  insert: "Einf\xFCgen",
  insertModule: "Modul",
  insertClassModule: "Klassenmodul",
  removeModule: "Entfernen von {module}...",
  removeTitle: "Modul entfernen",
  removeMessage: "M\xF6chten Sie {module} entfernen? Sein Code wird gel\xF6scht.",
  removeConfirm: "Entfernen",
  cannotRemoveDocument: "Ein Dokumentmodul kann nicht entfernt werden.",
  continueRun: "Fortsetzen",
  stepOver: "Prozedurschritt",
  stepOut: "Prozedur abschlie\xDFen",
  pauseRun: "Unterbrechen",
  toggleBreakpoint: "Haltepunkt ein/aus",
  clearBreakpoints: "Alle Haltepunkte l\xF6schen",
  pausedAt: "Angehalten in {procedure}, Zeile {line}",
  locals: "Lokalfenster",
  watches: "\xDCberwachung",
  callStack: "Aufrufliste",
  addWatch: "{name} \xFCberwachen",
  removeWatch: "\xDCberwachung von {name} entfernen",
  localName: "Name",
  localType: "Typ",
  localValue: "Wert",
  notAvailable: "Au\xDFerhalb des G\xFCltigkeitsbereichs",
  pauseToInspect: "Halten Sie ein Makro an, um die Variablen zu pr\xFCfen.",
  noWatches: "Geben Sie einen Ausdruck ein, oder w\xE4hlen Sie im Lokalfenster eine Variable zur \xDCberwachung aus.",
  watchExpression: "Ausdruck",
  watchPlaceholder: "Beispiel: count > 10",
  addExpression: "\xDCberwachung hinzuf\xFCgen",
  evaluateName: "{name} ist hier nicht verf\xFCgbar. Verwenden Sie einfache Variablen der ausgew\xE4hlten Prozedur und Konstanten. Prozeduren werden nie aufgerufen.",
  evaluateSyntax: "Dies ist kein einzelner g\xFCltiger Ausdruck.",
  evaluateLimit: "Die Auswertung des Ausdrucks hat zu lange gedauert.",
  evaluateType: "Das Ergebnis ist ein Objekt oder Array und kein einfacher Wert.",
  evaluateError: "Fehler {number}: {description}",
  incompleteSnapshot: "Die Aufrufliste oder die Variablen werden nur teilweise angezeigt.",
  deferredAt: "Unterbrechung in {procedure}, Zeile {line} angefordert.",
  breakpointSet: "Haltepunkt in {module}, Zeile {line} gesetzt.",
  breakpointRemoved: "Haltepunkt in {module}, Zeile {line} entfernt.",
  breakpoints: "Haltepunkte",
  breakpoint: "Haltepunkt",
  breakpointAt: "{module}, Zeile {line}",
  removeBreakpoint: "Haltepunkt aus {module}, Zeile {line} entfernen",
  noBreakpoints: "Keine Haltepunkte gesetzt. Dr\xFCcken Sie F9 in einer Codezeile, um einen zu setzen.",
  breakpointCondition: "Nur anhalten, wenn",
  conditionFor: "Bedingung f\xFCr {module}, Zeile {line}",
  conditionPlaceholder: "Immer anhalten",
  editCondition: "Haltepunktbedingung bearbeiten",
  conditionFailed: "Das Makro wurde angehalten, weil die Bedingung in Zeile {line} nicht gepr\xFCft werden konnte. {reason}",
  evaluateFrame: "Die Prozedur war bereits beendet.",
  evaluateStatement: "W\xE4hrend ein Makro angehalten ist, gibt dieses Fenster nur Werte aus. Verwenden Sie ? und einen Ausdruck.",
  runSub: "Sub ausf\xFChren",
  runShortcut: "Sub ausf\xFChren (F5)",
  reset: "Zur\xFCcksetzen",
  undo: "R\xFCckg\xE4ngig",
  redo: "Wiederholen",
  find: "Suchen",
  replace: "Ersetzen",
  procedure: "Prozedur",
  declarations: "(Deklarationen)",
  object: "Objekt",
  general: "(Allgemein)",
  codePane: "{module} (Code)",
  codeHint: "Dr\xFCcken Sie Esc und dann Tab, um den Code zu verlassen.",
  position: "Z {line}, Sp {column}",
  noModule: "W\xE4hlen Sie im Projekt-Explorer ein Modul aus, um seinen Code anzuzeigen.",
  lockedTitle: "Projekt kann nicht angezeigt werden",
  lockedMessage: "Dieses VBA-Projekt ist gesperrt. Seine Module k\xF6nnen nicht angezeigt oder ge\xE4ndert werden.",
  readOnly: "Schreibgesch\xFCtzt: Der Code kann nicht ge\xE4ndert werden.",
  running: "Wird ausgef\xFChrt",
  kindStandard: "Modul",
  kindClass: "Klassenmodul",
  kindDocument: "Dokument",
  kindForm: "UserForm",
  basicTitle: "Basic-Module ausw\xE4hlen",
  basicCopyTitle: "ODS-Kopie speichern",
  basicCopyIntro: "W\xE4hlen Sie die Basic-Module, die Sie behalten m\xF6chten. Schlie\xDFen Sie nur vertrauensw\xFCrdigen Code ein. Andere Skripte, Ereignisbindungen und Dialoge werden ausgelassen. Einige Funktionen k\xF6nnen verloren gehen. Das Original bleibt ge\xF6ffnet.",
  basicCopyNone: "Ohne Makros speichern",
  basicCopySelected: "Mit ausgew\xE4hlten Makros speichern",
  basicIntro: "W\xE4hlen Sie die ben\xF6tigten Module einschlie\xDFlich aller Hilfsmodule aus. Sie k\xF6nnen den Code pr\xFCfen, bevor Sie Makros aktivieren.",
  basicNext: "Weiter",
  basicEmpty: "In diesem Dokument wurden keine unterst\xFCtzten Basic-Module gefunden.",
  basicUnavailable: "Die ausgew\xE4hlten Basic-Module konnten nicht ge\xF6ffnet werden. W\xE4hlen Sie nur lokale Module mit eindeutigen Namen aus.",
  basicReadOnly: "Der importierte Basic-Code ist schreibgesch\xFCtzt. \xC4nderungen am Dokument wirken sich nicht auf die urspr\xFCnglichen Makros aus.",
  basicTrust: "Nur aktivieren, wenn Sie den ausgew\xE4hlten Modulen vertrauen ({modules}).",
  findWhat: "Suchen nach:",
  replaceWith: "Ersetzen durch:",
  findNext: "Weitersuchen",
  findPrevious: "Vorheriges suchen",
  replaceAll: "Alle ersetzen",
  matchCase: "Gro\xDF-/Kleinschreibung beachten",
  wholeWord: "Nur ganzes Wort suchen",
  closeFind: "Suche schlie\xDFen",
  matchCount: "{current} von {total}",
  noMatches: "Keine Treffer",
  replacedCount: "{count} ersetzt",
  immediate: "Direktbereich",
  clearImmediate: "Direktbereich leeren",
  errorList: "Fehler",
  noProblems: "Keine Probleme gefunden.",
  problemAt: "Zeile {line}, Spalte {column}",
  severityError: "Fehler",
  severityWarning: "Warnung",
  severityInfo: "Information",
  moreProblems: "{count} weitere Probleme werden nicht aufgef\xFChrt.",
  immediateInput: "Direktanweisung",
  immediatePlaceholder: "Anweisung oder ? und einen Ausdruck eingeben, dann Eingabetaste dr\xFCcken. Umschalt+Eingabe f\xFCgt eine Zeile hinzu.",
  resizeExplorer: "Gr\xF6\xDFe des Projekt-Explorers \xE4ndern",
  resizeBottom: "Gr\xF6\xDFe des unteren Bereichs \xE4ndern",
  hidePanel: "Bereich ausblenden",
  showPanel: "Bereich einblenden",
  securityWarning: "SICHERHEITSWARNUNG",
  securityRisk: "SICHERHEITSRISIKO",
  trustDisabled: "Makros wurden deaktiviert.",
  trustSigned: "Makros wurden deaktiviert. Das Projekt ist von {publisher} signiert, der nicht vertrauensw\xFCrdig ist.",
  trustSignedUnknown: "Makros wurden deaktiviert. Das Projekt ist signiert, aber sein Herausgeber ist nicht vertrauensw\xFCrdig.",
  trustSuspicious: "Dieses VBA-Projekt scheint unsicher zu sein, daher k\xF6nnen seine Makros nicht aktiviert werden.",
  trustInternet: "Makros sind blockiert, da diese Datei aus einer nicht vertrauensw\xFCrdigen Quelle stammt.",
  dismissMacroWarning: "Makrowarnung schlie\xDFen",
  enableContent: "Inhalt aktivieren",
  details: "Details",
  autoExecTitle: "Was automatisch ausgef\xFChrt wird",
  autoExecIntro: "Das Aktivieren des Inhalts f\xFChrt sofort diese Prozeduren aus:",
  autoExecNone: "Beim Aktivieren des Inhalts wird nichts automatisch ausgef\xFChrt.",
  sessionNote: "Dieser Host stellt VBA keine Dokumentobjekte bereit.",
  macrosOff: "Makros sind in dieser App deaktiviert.",
  enableToRun: "Makros sind deaktiviert. W\xE4hlen Sie in der Meldungsleiste \u201EInhalt aktivieren\u201C, um sie auszuf\xFChren.",
  projectLocked: "Das Projekt ist gesperrt.",
  projectUntrusted: "Diese Datei enth\xE4lt VBA-Code, den ihr Dateityp nicht deklariert. Der Code wird daher nie angezeigt oder ausgef\xFChrt.",
  projectUnreadable: "Das VBA-Projekt konnte nicht gelesen werden. Seine Makros k\xF6nnen daher weder angezeigt noch ausgef\xFChrt werden.",
  errorTitle: "Microsoft Visual Basic",
  runtimeError: "Laufzeitfehler '{number}':\n\n{description}",
  compileError: "Fehler beim Kompilieren:\n\n{description}",
  runStopped: "Das Makro wurde angehalten: {message}",
  editFailed: "Die \xC4nderung konnte nicht vorgenommen werden: {message}",
  groupObjectsExcel: "Microsoft Excel Objekte",
  groupObjectsWord: "Microsoft Word Objekte",
  groupObjectsPowerPoint: "Microsoft PowerPoint Objekte",
  groupObjectsVisio: "Visio-Objekte",
  groupForms: "Formulare",
  groupModules: "Module",
  groupClassModules: "Klassenmodule",
  saveMacrosTitle: "Makros behalten?",
  saveMacrosMessage: "Diese Datei enth\xE4lt jetzt ein VBA-Projekt, das ihr aktueller Dateityp nicht aufnehmen kann. Als Datei mit Makros (.{extension}) speichern?",
  noticeSignaturesRemoved: "Das VBA-Projekt wurde ge\xE4ndert, daher wurde seine digitale Signatur entfernt.",
  noticeMacroEnabled: "Die Datei wurde als Datei mit Makros (.{extension}) gespeichert.",
  noticeMacrosDropped: "Die Datei wurde ohne ihre Makros gespeichert.",
  saveCancelled: "Speichern abgebrochen. Ihre Makros bleiben im ge\xF6ffneten Dokument.",
  ...chunkJRDBDVHA_cjs.MACRO_SECURITY_COPY["de"],
  iconCritical: "Fehler",
  iconQuestion: "Frage",
  iconExclamation: "Warnung",
  iconInformation: "Information",
  defaultTitle: "Visual Basic"
};

// src/vba/strings/en.ts
var vbaStringsEn = {
  // Shared buttons
  ok: "OK",
  cancel: "Cancel",
  close: "Close",
  abort: "Abort",
  retry: "Retry",
  ignore: "Ignore",
  yes: "Yes",
  no: "No",
  // Macros dialog
  macrosTitle: "Macro",
  macroName: "Macro name:",
  macroList: "Macros",
  macrosIn: "Macros in:",
  description: "Description",
  run: "Run",
  stepInto: "Step Into",
  edit: "Edit",
  create: "Create",
  delete: "Delete",
  options: "Options...",
  noMacros: "There are no macros here.",
  noDescription: "No description.",
  stepIntoUnavailable: "Step Into is not available: this editor has no debugger.",
  macrosDisabled: "Macros are disabled in this document.",
  createNeedsNewName: "Type a new macro name to create a macro.",
  invalidMacroName: "Macro names start with a letter and use only letters, numbers and underscores (at most 255 characters).",
  deleteTitle: "Delete Macro",
  deleteMessage: "Do you want to delete the macro {name}?",
  optionsTitle: "Macro Options",
  optionsMacro: "Macro name: {name}",
  shortcutKey: "Shortcut key:",
  shortcutCtrl: "Ctrl+",
  shortcutCtrlShift: "Ctrl+Shift+",
  shortcutHint: "Type one letter. An uppercase letter adds Shift.",
  invalidShortcut: "The shortcut key must be a single letter.",
  cannotDeleteMacro: "The end of this macro is unclear. Open the VBA editor to remove it.",
  shortcutInUse: "Another macro already uses this shortcut.",
  // Editor
  editorTitle: "Visual Basic Editor",
  editorTitleProject: "Visual Basic Editor - {project}",
  toolbar: "Standard",
  projectExplorer: "Project - {project}",
  projectTree: "Project Explorer",
  showExplorer: "Project Explorer",
  properties: "Properties - {module}",
  nameProperty: "(Name)",
  invalidModuleName: "Module names start with a letter and use only letters, numbers and underscores (at most 31 characters).",
  duplicateModuleName: "The name {name} is already in use.",
  insert: "Insert",
  insertModule: "Module",
  insertClassModule: "Class Module",
  removeModule: "Remove {module}...",
  removeTitle: "Remove Module",
  removeMessage: "Do you want to remove {module}? Its code is deleted.",
  removeConfirm: "Remove",
  cannotRemoveDocument: "A document module cannot be removed.",
  continueRun: "Continue",
  stepOver: "Step Over",
  stepOut: "Step Out",
  pauseRun: "Break",
  toggleBreakpoint: "Toggle Breakpoint",
  clearBreakpoints: "Clear All Breakpoints",
  pausedAt: "Paused in {procedure} at line {line}",
  locals: "Locals",
  watches: "Watches",
  callStack: "Call stack",
  addWatch: "Watch {name}",
  removeWatch: "Remove watch for {name}",
  localName: "Name",
  localType: "Type",
  localValue: "Value",
  notAvailable: "Out of scope",
  pauseToInspect: "Pause a macro to inspect its variables.",
  noWatches: "Type an expression, or choose a variable in Locals to watch it.",
  watchExpression: "Expression",
  watchPlaceholder: "For example: count > 10",
  addExpression: "Add Watch",
  evaluateName: "{name} is not available here. Use simple variables of the selected procedure and constants. Procedures are never called.",
  evaluateSyntax: "This is not a single valid expression.",
  evaluateLimit: "The expression took too long.",
  evaluateType: "The result is an object or array, not a simple value.",
  evaluateError: "Error {number}: {description}",
  incompleteSnapshot: "Only part of the call stack or variables could be shown.",
  deferredAt: "Break requested in {procedure} at line {line}.",
  breakpointSet: "Breakpoint set in {module} at line {line}.",
  breakpointRemoved: "Breakpoint removed from {module} at line {line}.",
  breakpoints: "Breakpoints",
  breakpoint: "Breakpoint",
  breakpointAt: "{module}, line {line}",
  removeBreakpoint: "Remove breakpoint from {module}, line {line}",
  noBreakpoints: "No breakpoints are set. Press F9 on a line of code to set one.",
  breakpointCondition: "Pause only when",
  conditionFor: "Condition for {module}, line {line}",
  conditionPlaceholder: "Always pause",
  editCondition: "Edit Breakpoint Condition",
  conditionFailed: "The macro paused because the condition on line {line} could not be checked. {reason}",
  evaluateFrame: "The procedure had already finished.",
  evaluateStatement: "While a macro is paused, this window only prints values. Use ? and an expression.",
  runSub: "Run Sub",
  runShortcut: "Run Sub (F5)",
  reset: "Reset",
  undo: "Undo",
  redo: "Redo",
  find: "Find",
  replace: "Replace",
  procedure: "Procedure",
  declarations: "(Declarations)",
  object: "Object",
  general: "(General)",
  codePane: "{module} (Code)",
  codeHint: "Press Escape and then Tab to move out of the code.",
  position: "Ln {line}, Col {column}",
  noModule: "Select a module in the Project Explorer to see its code.",
  lockedTitle: "Project is unviewable",
  lockedMessage: "This VBA project is locked. Its modules cannot be viewed or changed.",
  readOnly: "Read-only: the code cannot be changed.",
  running: "Running",
  kindStandard: "Module",
  kindClass: "Class Module",
  kindDocument: "Document",
  kindForm: "UserForm",
  basicTitle: "Choose Basic modules",
  basicCopyTitle: "Save an ODS copy",
  basicCopyIntro: "Select the Basic modules to keep. Only include code you trust. The copy omits other scripts, event bindings and dialogs. Some workbook features may be lost. The original stays open.",
  basicCopyNone: "Save without macros",
  basicCopySelected: "Save with selected macros",
  basicIntro: "Select the modules this document needs, including any helpers. You can review the code before enabling macros.",
  basicNext: "Continue",
  basicEmpty: "No supported Basic modules were found in this document.",
  basicUnavailable: "The selected Basic modules could not be opened. Select only local modules with unique names.",
  basicReadOnly: "The imported Basic source is read-only. Changes to the document do not change the original macros.",
  basicTrust: "Enable only if you trust the selected modules ({modules}).",
  findWhat: "Find what:",
  replaceWith: "Replace with:",
  findNext: "Find Next",
  findPrevious: "Find Previous",
  replaceAll: "Replace All",
  matchCase: "Match Case",
  wholeWord: "Find Whole Word Only",
  closeFind: "Close Find",
  matchCount: "{current} of {total}",
  noMatches: "No matches",
  replacedCount: "{count} replaced",
  immediate: "Immediate",
  clearImmediate: "Clear Immediate window",
  errorList: "Errors",
  noProblems: "No problems found.",
  problemAt: "Line {line}, column {column}",
  severityError: "Error",
  severityWarning: "Warning",
  severityInfo: "Information",
  moreProblems: "{count} more problems are not listed.",
  immediateInput: "Immediate statement",
  immediatePlaceholder: "Type a statement, or ? and an expression, then press Enter. Shift+Enter adds a line.",
  resizeExplorer: "Resize the Project Explorer",
  resizeBottom: "Resize the bottom panel",
  hidePanel: "Hide panel",
  showPanel: "Show panel",
  // Trust bar
  securityWarning: "SECURITY WARNING",
  securityRisk: "SECURITY RISK",
  trustDisabled: "Macros have been disabled.",
  trustSigned: "Macros have been disabled. The project is signed by {publisher}, who is not trusted.",
  trustSignedUnknown: "Macros have been disabled. The project is signed, but its publisher is not trusted.",
  trustSuspicious: "This VBA project looks unsafe, so its macros cannot be enabled.",
  trustInternet: "Macros are blocked because this file came from an untrusted source.",
  dismissMacroWarning: "Dismiss macro warning",
  enableContent: "Enable Content",
  details: "Details",
  autoExecTitle: "What runs automatically",
  autoExecIntro: "Enabling content runs these procedures at once:",
  autoExecNone: "Nothing runs automatically when content is enabled.",
  // Macro sessions (products)
  sessionNote: "This host does not expose document objects to VBA.",
  macrosOff: "Macros are turned off in this app.",
  enableToRun: "Macros are disabled. Select Enable Content on the message bar to run them.",
  projectLocked: "The project is locked.",
  projectUntrusted: "This file holds VBA code its file type does not declare, so the code is never shown or run.",
  projectUnreadable: "The VBA project could not be read, so its macros cannot be shown or run.",
  errorTitle: "Microsoft Visual Basic",
  runtimeError: "Run-time error '{number}':\n\n{description}",
  compileError: "Compile error:\n\n{description}",
  runStopped: "The macro was stopped: {message}",
  editFailed: "The change could not be made: {message}",
  groupObjectsExcel: "Microsoft Excel Objects",
  groupObjectsWord: "Microsoft Word Objects",
  groupObjectsPowerPoint: "Microsoft PowerPoint Objects",
  groupObjectsVisio: "Visio Objects",
  groupForms: "Forms",
  groupModules: "Modules",
  groupClassModules: "Class Modules",
  saveMacrosTitle: "Keep the macros?",
  saveMacrosMessage: "This file now has a VBA project, which its current file type cannot hold. Save it as a macro-enabled file (.{extension})?",
  noticeSignaturesRemoved: "The VBA project changed, so its digital signature was removed.",
  noticeMacroEnabled: "The file was saved as a macro-enabled file (.{extension}).",
  noticeMacrosDropped: "The file was saved without its macros.",
  saveCancelled: "Save cancelled. Your macros are still in the open document.",
  ...chunkJRDBDVHA_cjs.MACRO_SECURITY_COPY["en"],
  // MsgBox icons (spoken, never shown)
  iconCritical: "Error",
  iconQuestion: "Question",
  iconExclamation: "Warning",
  iconInformation: "Information",
  defaultTitle: "Visual Basic"
};

// src/vba/strings/es.ts
var vbaStringsEs = {
  ok: "Aceptar",
  cancel: "Cancelar",
  close: "Cerrar",
  abort: "Anular",
  retry: "Reintentar",
  ignore: "Omitir",
  yes: "S\xED",
  no: "No",
  macrosTitle: "Macro",
  macroName: "Nombre de la macro:",
  macroList: "Macros",
  macrosIn: "Macros en:",
  description: "Descripci\xF3n",
  run: "Ejecutar",
  stepInto: "Paso a paso",
  edit: "Modificar",
  create: "Crear",
  delete: "Eliminar",
  options: "Opciones...",
  noMacros: "Aqu\xED no hay macros.",
  noDescription: "Sin descripci\xF3n.",
  stepIntoUnavailable: "Paso a paso no est\xE1 disponible: este editor no tiene depurador.",
  macrosDisabled: "Las macros est\xE1n deshabilitadas en este documento.",
  createNeedsNewName: "Escriba un nombre de macro nuevo para crear una macro.",
  invalidMacroName: "Los nombres de macro empiezan por una letra y solo usan letras, n\xFAmeros y guiones bajos (255 caracteres como m\xE1ximo).",
  deleteTitle: "Eliminar macro",
  deleteMessage: "\xBFDesea eliminar la macro {name}?",
  optionsTitle: "Opciones de la macro",
  optionsMacro: "Nombre de la macro: {name}",
  shortcutKey: "Tecla de m\xE9todo abreviado:",
  shortcutCtrl: "Ctrl+",
  shortcutCtrlShift: "Ctrl+May\xFAs+",
  shortcutHint: "Escriba una letra. Una may\xFAscula a\xF1ade May\xFAs.",
  invalidShortcut: "La tecla de m\xE9todo abreviado debe ser una sola letra.",
  cannotDeleteMacro: "No se puede determinar el final de esta macro. Abra el editor de VBA para eliminarla.",
  shortcutInUse: "Otra macro ya usa este m\xE9todo abreviado.",
  editorTitle: "Editor de Visual Basic",
  editorTitleProject: "Editor de Visual Basic - {project}",
  toolbar: "Est\xE1ndar",
  projectExplorer: "Proyecto - {project}",
  projectTree: "Explorador de proyectos",
  showExplorer: "Explorador de proyectos",
  properties: "Propiedades - {module}",
  nameProperty: "(Name)",
  invalidModuleName: "Los nombres de m\xF3dulo empiezan por una letra y solo usan letras, n\xFAmeros y guiones bajos (31 caracteres como m\xE1ximo).",
  duplicateModuleName: "El nombre {name} ya est\xE1 en uso.",
  insert: "Insertar",
  insertModule: "M\xF3dulo",
  insertClassModule: "M\xF3dulo de clase",
  removeModule: "Quitar {module}...",
  removeTitle: "Quitar m\xF3dulo",
  removeMessage: "\xBFDesea quitar {module}? Su c\xF3digo se eliminar\xE1.",
  removeConfirm: "Quitar",
  cannotRemoveDocument: "Un m\xF3dulo de documento no se puede quitar.",
  continueRun: "Continuar",
  stepOver: "Paso a paso por procedimientos",
  stepOut: "Paso a paso para salir",
  pauseRun: "Interrumpir",
  toggleBreakpoint: "Alternar punto de interrupci\xF3n",
  clearBreakpoints: "Borrar todos los puntos de interrupci\xF3n",
  pausedAt: "En pausa en {procedure}, l\xEDnea {line}",
  locals: "Variables locales",
  watches: "Inspecciones",
  callStack: "Pila de llamadas",
  addWatch: "Inspeccionar {name}",
  removeWatch: "Quitar inspecci\xF3n de {name}",
  localName: "Nombre",
  localType: "Tipo",
  localValue: "Valor",
  notAvailable: "Fuera del \xE1mbito",
  pauseToInspect: "Pon una macro en pausa para ver sus variables.",
  noWatches: "Escribe una expresi\xF3n o selecciona una variable local para inspeccionarla.",
  watchExpression: "Expresi\xF3n",
  watchPlaceholder: "Por ejemplo: count > 10",
  addExpression: "Agregar inspecci\xF3n",
  evaluateName: "{name} no est\xE1 disponible aqu\xED. Usa variables simples del procedimiento seleccionado y constantes. Nunca se llama a procedimientos.",
  evaluateSyntax: "No es una \xFAnica expresi\xF3n v\xE1lida.",
  evaluateLimit: "La expresi\xF3n tard\xF3 demasiado.",
  evaluateType: "El resultado es un objeto o una matriz, no un valor simple.",
  evaluateError: "Error {number}: {description}",
  incompleteSnapshot: "Solo se muestra parte de la pila de llamadas o de las variables.",
  deferredAt: "Se solicit\xF3 una pausa en {procedure}, l\xEDnea {line}.",
  breakpointSet: "Punto de interrupci\xF3n establecido en {module}, l\xEDnea {line}.",
  breakpointRemoved: "Punto de interrupci\xF3n quitado de {module}, l\xEDnea {line}.",
  breakpoints: "Puntos de interrupci\xF3n",
  breakpoint: "Punto de interrupci\xF3n",
  breakpointAt: "{module}, l\xEDnea {line}",
  removeBreakpoint: "Quitar el punto de interrupci\xF3n de {module}, l\xEDnea {line}",
  noBreakpoints: "No hay puntos de interrupci\xF3n. Presiona F9 en una l\xEDnea de c\xF3digo para agregar uno.",
  breakpointCondition: "Pausar solo si",
  conditionFor: "Condici\xF3n para {module}, l\xEDnea {line}",
  conditionPlaceholder: "Pausar siempre",
  editCondition: "Editar condici\xF3n del punto de interrupci\xF3n",
  conditionFailed: "La macro se paus\xF3 porque no se pudo comprobar la condici\xF3n de la l\xEDnea {line}. {reason}",
  evaluateFrame: "El procedimiento ya hab\xEDa terminado.",
  evaluateStatement: "Mientras una macro est\xE1 en pausa, esta ventana solo muestra valores. Usa ? y una expresi\xF3n.",
  runSub: "Ejecutar Sub",
  runShortcut: "Ejecutar Sub (F5)",
  reset: "Restablecer",
  undo: "Deshacer",
  redo: "Rehacer",
  find: "Buscar",
  replace: "Reemplazar",
  procedure: "Procedimiento",
  declarations: "(Declaraciones)",
  object: "Objeto",
  general: "(General)",
  codePane: "{module} (C\xF3digo)",
  codeHint: "Presione Esc y luego Tab para salir del c\xF3digo.",
  position: "L\xEDn {line}, Col {column}",
  noModule: "Seleccione un m\xF3dulo en el Explorador de proyectos para ver su c\xF3digo.",
  lockedTitle: "El proyecto no se puede ver",
  lockedMessage: "Este proyecto de VBA est\xE1 bloqueado. Sus m\xF3dulos no se pueden ver ni cambiar.",
  readOnly: "Solo lectura: el c\xF3digo no se puede cambiar.",
  running: "En ejecuci\xF3n",
  kindStandard: "M\xF3dulo",
  kindClass: "M\xF3dulo de clase",
  kindDocument: "Documento",
  kindForm: "UserForm",
  basicTitle: "Elegir m\xF3dulos de Basic",
  basicCopyTitle: "Guardar una copia ODS",
  basicCopyIntro: "Seleccione los m\xF3dulos de Basic que quiera conservar. Incluya solo c\xF3digo de confianza. Se omiten los dem\xE1s scripts, las asignaciones de eventos y los di\xE1logos. Se pueden perder algunas funciones del libro. El original permanece abierto.",
  basicCopyNone: "Guardar sin macros",
  basicCopySelected: "Guardar con las macros seleccionadas",
  basicIntro: "Seleccione los m\xF3dulos que necesita el documento, incluidos los auxiliares. Puede revisar el c\xF3digo antes de habilitar las macros.",
  basicNext: "Continuar",
  basicEmpty: "No se encontraron m\xF3dulos de Basic compatibles en este documento.",
  basicUnavailable: "No se pudieron abrir los m\xF3dulos de Basic seleccionados. Seleccione solo m\xF3dulos locales con nombres \xFAnicos.",
  basicReadOnly: "El c\xF3digo de Basic importado es de solo lectura. Los cambios en el documento no modifican las macros originales.",
  basicTrust: "Habilite las macros solo si conf\xEDa en los m\xF3dulos seleccionados ({modules}).",
  findWhat: "Buscar:",
  replaceWith: "Reemplazar con:",
  findNext: "Buscar siguiente",
  findPrevious: "Buscar anterior",
  replaceAll: "Reemplazar todo",
  matchCase: "Coincidir may\xFAsculas y min\xFAsculas",
  wholeWord: "Solo palabras completas",
  closeFind: "Cerrar b\xFAsqueda",
  matchCount: "{current} de {total}",
  noMatches: "Sin coincidencias",
  replacedCount: "{count} reemplazados",
  immediate: "Inmediato",
  clearImmediate: "Borrar la ventana Inmediato",
  errorList: "Errores",
  noProblems: "No se encontraron problemas.",
  problemAt: "L\xEDnea {line}, columna {column}",
  severityError: "Error",
  severityWarning: "Advertencia",
  severityInfo: "Informaci\xF3n",
  moreProblems: "No se muestran {count} problemas m\xE1s.",
  immediateInput: "Instrucci\xF3n inmediata",
  immediatePlaceholder: "Escriba una instrucci\xF3n, o ? y una expresi\xF3n, y presione Entrar. May\xFAs+Entrar agrega una l\xEDnea.",
  resizeExplorer: "Cambiar el tama\xF1o del Explorador de proyectos",
  resizeBottom: "Cambiar el tama\xF1o del panel inferior",
  hidePanel: "Ocultar panel",
  showPanel: "Mostrar panel",
  securityWarning: "ADVERTENCIA DE SEGURIDAD",
  securityRisk: "RIESGO DE SEGURIDAD",
  trustDisabled: "Las macros se han deshabilitado.",
  trustSigned: "Las macros se han deshabilitado. El proyecto est\xE1 firmado por {publisher}, que no es de confianza.",
  trustSignedUnknown: "Las macros se han deshabilitado. El proyecto est\xE1 firmado, pero su editor no es de confianza.",
  trustSuspicious: "Este proyecto de VBA parece peligroso, por lo que sus macros no se pueden habilitar.",
  trustInternet: "Las macros est\xE1n bloqueadas porque este archivo procede de un origen no confiable.",
  dismissMacroWarning: "Cerrar aviso de macros",
  enableContent: "Habilitar contenido",
  details: "Detalles",
  autoExecTitle: "Qu\xE9 se ejecuta autom\xE1ticamente",
  autoExecIntro: "Habilitar el contenido ejecuta enseguida estos procedimientos:",
  autoExecNone: "Nada se ejecuta autom\xE1ticamente al habilitar el contenido.",
  sessionNote: "Este entorno no proporciona objetos de documento a VBA.",
  macrosOff: "Las macros est\xE1n desactivadas en esta aplicaci\xF3n.",
  enableToRun: "Las macros est\xE1n deshabilitadas. Seleccione Habilitar contenido en la barra de mensajes para ejecutarlas.",
  projectLocked: "El proyecto est\xE1 bloqueado.",
  projectUntrusted: "Este archivo contiene c\xF3digo VBA que su tipo de archivo no declara, por lo que el c\xF3digo nunca se muestra ni se ejecuta.",
  projectUnreadable: "No se pudo leer el proyecto VBA, por lo que sus macros no se pueden mostrar ni ejecutar.",
  errorTitle: "Microsoft Visual Basic",
  runtimeError: "Se ha producido el error '{number}' en tiempo de ejecuci\xF3n:\n\n{description}",
  compileError: "Error de compilaci\xF3n:\n\n{description}",
  runStopped: "La macro se detuvo: {message}",
  editFailed: "No se pudo realizar el cambio: {message}",
  groupObjectsExcel: "Microsoft Excel Objetos",
  groupObjectsWord: "Microsoft Word Objetos",
  groupObjectsPowerPoint: "Microsoft PowerPoint Objetos",
  groupObjectsVisio: "Objetos de Visio",
  groupForms: "Formularios",
  groupModules: "M\xF3dulos",
  groupClassModules: "M\xF3dulos de clase",
  saveMacrosTitle: "\xBFConservar las macros?",
  saveMacrosMessage: "Este archivo tiene ahora un proyecto VBA, que su tipo de archivo actual no puede contener. \xBFGuardarlo como archivo habilitado para macros (.{extension})?",
  noticeSignaturesRemoved: "El proyecto VBA cambi\xF3, por lo que se quit\xF3 su firma digital.",
  noticeMacroEnabled: "El archivo se guard\xF3 como archivo habilitado para macros (.{extension}).",
  noticeMacrosDropped: "El archivo se guard\xF3 sin sus macros.",
  saveCancelled: "Se cancel\xF3 el guardado. Las macros siguen en el documento abierto.",
  ...chunkJRDBDVHA_cjs.MACRO_SECURITY_COPY["es"],
  iconCritical: "Error",
  iconQuestion: "Pregunta",
  iconExclamation: "Advertencia",
  iconInformation: "Informaci\xF3n",
  defaultTitle: "Visual Basic"
};

// src/vba/strings/fr.ts
var vbaStringsFr = {
  ok: "OK",
  cancel: "Annuler",
  close: "Fermer",
  abort: "Abandonner",
  retry: "R\xE9essayer",
  ignore: "Ignorer",
  yes: "Oui",
  no: "Non",
  macrosTitle: "Macro",
  macroName: "Nom de la macro :",
  macroList: "Macros",
  macrosIn: "Macros dans :",
  description: "Description",
  run: "Ex\xE9cuter",
  stepInto: "Pas \xE0 pas d\xE9taill\xE9",
  edit: "Modifier",
  create: "Cr\xE9er",
  delete: "Supprimer",
  options: "Options...",
  noMacros: "Il n'y a aucune macro ici.",
  noDescription: "Aucune description.",
  stepIntoUnavailable: "Le pas \xE0 pas d\xE9taill\xE9 n'est pas disponible : cet \xE9diteur n'a pas de d\xE9bogueur.",
  macrosDisabled: "Les macros sont d\xE9sactiv\xE9es dans ce document.",
  createNeedsNewName: "Tapez un nouveau nom de macro pour cr\xE9er une macro.",
  invalidMacroName: "Un nom de macro commence par une lettre et ne contient que des lettres, des chiffres et des traits de soulignement (255 caract\xE8res au plus).",
  deleteTitle: "Supprimer la macro",
  deleteMessage: "Voulez-vous supprimer la macro {name} ?",
  optionsTitle: "Options de macro",
  optionsMacro: "Nom de la macro : {name}",
  shortcutKey: "Touche de raccourci :",
  shortcutCtrl: "Ctrl+",
  shortcutCtrlShift: "Ctrl+Maj+",
  shortcutHint: "Tapez une lettre. Une majuscule ajoute Maj.",
  invalidShortcut: "La touche de raccourci doit \xEAtre une seule lettre.",
  cannotDeleteMacro: "La fin de cette macro est incertaine. Ouvrez l\u2019\xE9diteur VBA pour la supprimer.",
  shortcutInUse: "Une autre macro utilise d\xE9j\xE0 ce raccourci.",
  editorTitle: "\xC9diteur Visual Basic",
  editorTitleProject: "\xC9diteur Visual Basic - {project}",
  toolbar: "Standard",
  projectExplorer: "Projet - {project}",
  projectTree: "Explorateur de projets",
  showExplorer: "Explorateur de projets",
  properties: "Propri\xE9t\xE9s - {module}",
  nameProperty: "(Name)",
  invalidModuleName: "Un nom de module commence par une lettre et ne contient que des lettres, des chiffres et des traits de soulignement (31 caract\xE8res au plus).",
  duplicateModuleName: "Le nom {name} est d\xE9j\xE0 utilis\xE9.",
  insert: "Insertion",
  insertModule: "Module",
  insertClassModule: "Module de classe",
  removeModule: "Supprimer {module}...",
  removeTitle: "Supprimer le module",
  removeMessage: "Voulez-vous supprimer {module} ? Son code est effac\xE9.",
  removeConfirm: "Supprimer",
  cannotRemoveDocument: "Un module de document ne peut pas \xEAtre supprim\xE9.",
  continueRun: "Continuer",
  stepOver: "Pas \xE0 pas principal",
  stepOut: "Pas \xE0 pas sortant",
  pauseRun: "Interrompre",
  toggleBreakpoint: "Basculer le point d\u2019arr\xEAt",
  clearBreakpoints: "Effacer tous les points d\u2019arr\xEAt",
  pausedAt: "En pause dans {procedure}, ligne {line}",
  locals: "Variables locales",
  watches: "Espions",
  callStack: "Pile des appels",
  addWatch: "Espionner {name}",
  removeWatch: "Supprimer l\u2019espion de {name}",
  localName: "Nom",
  localType: "Type",
  localValue: "Valeur",
  notAvailable: "Hors de port\xE9e",
  pauseToInspect: "Suspendez une macro pour examiner ses variables.",
  noWatches: "Tapez une expression ou choisissez une variable locale \xE0 espionner.",
  watchExpression: "Expression",
  watchPlaceholder: "Par exemple : count > 10",
  addExpression: "Ajouter un espion",
  evaluateName: "{name} n\u2019est pas disponible ici. Utilisez les variables simples de la proc\xE9dure s\xE9lectionn\xE9e et les constantes. Aucune proc\xE9dure n\u2019est appel\xE9e.",
  evaluateSyntax: "Ce n\u2019est pas une expression unique valide.",
  evaluateLimit: "L\u2019\xE9valuation de l\u2019expression a pris trop de temps.",
  evaluateType: "Le r\xE9sultat est un objet ou un tableau, pas une valeur simple.",
  evaluateError: "Erreur {number} : {description}",
  incompleteSnapshot: "La pile des appels ou les variables sont affich\xE9es en partie.",
  deferredAt: "Interruption demand\xE9e dans {procedure}, ligne {line}.",
  breakpointSet: "Point d\u2019arr\xEAt ajout\xE9 dans {module}, ligne {line}.",
  breakpointRemoved: "Point d\u2019arr\xEAt supprim\xE9 de {module}, ligne {line}.",
  breakpoints: "Points d\u2019arr\xEAt",
  breakpoint: "Point d\u2019arr\xEAt",
  breakpointAt: "{module}, ligne {line}",
  removeBreakpoint: "Supprimer le point d\u2019arr\xEAt de {module}, ligne {line}",
  noBreakpoints: "Aucun point d\u2019arr\xEAt. Appuyez sur F9 sur une ligne de code pour en ajouter un.",
  breakpointCondition: "Suspendre seulement si",
  conditionFor: "Condition pour {module}, ligne {line}",
  conditionPlaceholder: "Toujours suspendre",
  editCondition: "Modifier la condition du point d\u2019arr\xEAt",
  conditionFailed: "La macro est suspendue, car la condition de la ligne {line} n\u2019a pas pu \xEAtre v\xE9rifi\xE9e. {reason}",
  evaluateFrame: "La proc\xE9dure \xE9tait d\xE9j\xE0 termin\xE9e.",
  evaluateStatement: "Lorsqu\u2019une macro est suspendue, cette fen\xEAtre affiche uniquement des valeurs. Utilisez ? suivi d\u2019une expression.",
  runSub: "Ex\xE9cuter Sub",
  runShortcut: "Ex\xE9cuter Sub (F5)",
  reset: "R\xE9initialiser",
  undo: "Annuler",
  redo: "R\xE9tablir",
  find: "Rechercher",
  replace: "Remplacer",
  procedure: "Proc\xE9dure",
  declarations: "(D\xE9clarations)",
  object: "Objet",
  general: "(G\xE9n\xE9ral)",
  codePane: "{module} (Code)",
  codeHint: "Appuyez sur \xC9chap puis sur Tab pour quitter le code.",
  position: "Li {line}, Col {column}",
  noModule: "S\xE9lectionnez un module dans l'Explorateur de projets pour voir son code.",
  lockedTitle: "Projet non affichable",
  lockedMessage: "Ce projet VBA est verrouill\xE9. Ses modules ne peuvent \xEAtre ni affich\xE9s ni modifi\xE9s.",
  readOnly: "Lecture seule : le code ne peut pas \xEAtre modifi\xE9.",
  running: "En cours d'ex\xE9cution",
  kindStandard: "Module",
  kindClass: "Module de classe",
  kindDocument: "Document",
  kindForm: "UserForm",
  basicTitle: "Choisir les modules Basic",
  basicCopyTitle: "Enregistrer une copie ODS",
  basicCopyIntro: "S\xE9lectionnez les modules Basic \xE0 conserver. Incluez uniquement du code de confiance. La copie exclut les autres scripts, les associations d\u2019\xE9v\xE9nements et les bo\xEEtes de dialogue. Certaines fonctions du classeur peuvent \xEAtre perdues. L\u2019original reste ouvert.",
  basicCopyNone: "Enregistrer sans macros",
  basicCopySelected: "Enregistrer avec les macros s\xE9lectionn\xE9es",
  basicIntro: "S\xE9lectionnez les modules dont ce document a besoin, y compris les modules auxiliaires. Vous pourrez v\xE9rifier le code avant d\u2019activer les macros.",
  basicNext: "Continuer",
  basicEmpty: "Aucun module Basic pris en charge dans ce document.",
  basicUnavailable: "Impossible d\u2019ouvrir les modules Basic s\xE9lectionn\xE9s. S\xE9lectionnez uniquement des modules locaux portant des noms uniques.",
  basicReadOnly: "Le code Basic import\xE9 est en lecture seule. Les modifications du document ne changent pas les macros d\u2019origine.",
  basicTrust: "Activez les macros uniquement si vous faites confiance aux modules s\xE9lectionn\xE9s ({modules}).",
  findWhat: "Rechercher :",
  replaceWith: "Remplacer par :",
  findNext: "Suivant",
  findPrevious: "Pr\xE9c\xE9dent",
  replaceAll: "Remplacer tout",
  matchCase: "Respecter la casse",
  wholeWord: "Mot entier uniquement",
  closeFind: "Fermer la recherche",
  matchCount: "{current} sur {total}",
  noMatches: "Aucun r\xE9sultat",
  replacedCount: "{count} remplac\xE9(s)",
  immediate: "Ex\xE9cution",
  clearImmediate: "Effacer la fen\xEAtre Ex\xE9cution",
  errorList: "Erreurs",
  noProblems: "Aucun probl\xE8me trouv\xE9.",
  problemAt: "Ligne {line}, colonne {column}",
  severityError: "Erreur",
  severityWarning: "Avertissement",
  severityInfo: "Information",
  moreProblems: "{count} autres probl\xE8mes ne sont pas list\xE9s.",
  immediateInput: "Instruction d'ex\xE9cution",
  immediatePlaceholder: "Tapez une instruction, ou ? et une expression, puis appuyez sur Entr\xE9e. Maj+Entr\xE9e ajoute une ligne.",
  resizeExplorer: "Redimensionner l'Explorateur de projets",
  resizeBottom: "Redimensionner le volet inf\xE9rieur",
  hidePanel: "Masquer le volet",
  showPanel: "Afficher le volet",
  securityWarning: "AVERTISSEMENT DE S\xC9CURIT\xC9",
  securityRisk: "RISQUE DE S\xC9CURIT\xC9",
  trustDisabled: "Les macros ont \xE9t\xE9 d\xE9sactiv\xE9es.",
  trustSigned: "Les macros ont \xE9t\xE9 d\xE9sactiv\xE9es. Le projet est sign\xE9 par {publisher}, qui n'est pas approuv\xE9.",
  trustSignedUnknown: "Les macros ont \xE9t\xE9 d\xE9sactiv\xE9es. Le projet est sign\xE9, mais son \xE9diteur n'est pas approuv\xE9.",
  trustSuspicious: "Ce projet VBA semble dangereux, ses macros ne peuvent donc pas \xEAtre activ\xE9es.",
  trustInternet: "Les macros sont bloqu\xE9es, car ce fichier provient d'une source non fiable.",
  dismissMacroWarning: "Fermer l\u2019avertissement sur les macros",
  enableContent: "Activer le contenu",
  details: "D\xE9tails",
  autoExecTitle: "Ce qui s'ex\xE9cute automatiquement",
  autoExecIntro: "Activer le contenu ex\xE9cute aussit\xF4t ces proc\xE9dures :",
  autoExecNone: "Rien ne s'ex\xE9cute automatiquement lorsque le contenu est activ\xE9.",
  sessionNote: "Cet environnement ne fournit pas d\u2019objets de document \xE0 VBA.",
  macrosOff: "Les macros sont d\xE9sactiv\xE9es dans cette application.",
  enableToRun: "Les macros sont d\xE9sactiv\xE9es. S\xE9lectionnez Activer le contenu dans la barre de messages pour les ex\xE9cuter.",
  projectLocked: "Le projet est verrouill\xE9.",
  projectUntrusted: "Ce fichier contient du code VBA que son type de fichier ne d\xE9clare pas : ce code n'est jamais affich\xE9 ni ex\xE9cut\xE9.",
  projectUnreadable: "Le projet VBA n'a pas pu \xEAtre lu : ses macros ne peuvent \xEAtre ni affich\xE9es ni ex\xE9cut\xE9es.",
  errorTitle: "Microsoft Visual Basic",
  runtimeError: "Erreur d'ex\xE9cution '{number}' :\n\n{description}",
  compileError: "Erreur de compilation :\n\n{description}",
  runStopped: "La macro a \xE9t\xE9 arr\xEAt\xE9e : {message}",
  editFailed: "La modification n'a pas pu \xEAtre effectu\xE9e : {message}",
  groupObjectsExcel: "Microsoft Excel Objets",
  groupObjectsWord: "Microsoft Word Objets",
  groupObjectsPowerPoint: "Microsoft PowerPoint Objets",
  groupObjectsVisio: "Objets Visio",
  groupForms: "Feuilles",
  groupModules: "Modules",
  groupClassModules: "Modules de classe",
  saveMacrosTitle: "Conserver les macros ?",
  saveMacrosMessage: "Ce fichier contient maintenant un projet VBA, que son type de fichier actuel ne peut pas contenir. L'enregistrer comme fichier prenant en charge les macros (.{extension}) ?",
  noticeSignaturesRemoved: "Le projet VBA a chang\xE9 : sa signature num\xE9rique a \xE9t\xE9 supprim\xE9e.",
  noticeMacroEnabled: "Le fichier a \xE9t\xE9 enregistr\xE9 comme fichier prenant en charge les macros (.{extension}).",
  noticeMacrosDropped: "Le fichier a \xE9t\xE9 enregistr\xE9 sans ses macros.",
  saveCancelled: "Enregistrement annul\xE9. Vos macros restent dans le document ouvert.",
  ...chunkJRDBDVHA_cjs.MACRO_SECURITY_COPY["fr"],
  iconCritical: "Erreur",
  iconQuestion: "Question",
  iconExclamation: "Avertissement",
  iconInformation: "Information",
  defaultTitle: "Visual Basic"
};

// src/vba/strings/ja.ts
var vbaStringsJa = {
  ok: "OK",
  cancel: "\u30AD\u30E3\u30F3\u30BB\u30EB",
  close: "\u9589\u3058\u308B",
  abort: "\u4E2D\u6B62",
  retry: "\u518D\u8A66\u884C",
  ignore: "\u7121\u8996",
  yes: "\u306F\u3044",
  no: "\u3044\u3044\u3048",
  macrosTitle: "\u30DE\u30AF\u30ED",
  macroName: "\u30DE\u30AF\u30ED\u540D:",
  macroList: "\u30DE\u30AF\u30ED",
  macrosIn: "\u30DE\u30AF\u30ED\u306E\u4FDD\u5B58\u5148:",
  description: "\u8AAC\u660E",
  run: "\u5B9F\u884C",
  stepInto: "\u30B9\u30C6\u30C3\u30D7 \u30A4\u30F3",
  edit: "\u7DE8\u96C6",
  create: "\u4F5C\u6210",
  delete: "\u524A\u9664",
  options: "\u30AA\u30D7\u30B7\u30E7\u30F3...",
  noMacros: "\u3053\u3053\u306B\u306F\u30DE\u30AF\u30ED\u304C\u3042\u308A\u307E\u305B\u3093\u3002",
  noDescription: "\u8AAC\u660E\u306F\u3042\u308A\u307E\u305B\u3093\u3002",
  stepIntoUnavailable: "\u30B9\u30C6\u30C3\u30D7 \u30A4\u30F3\u306F\u4F7F\u7528\u3067\u304D\u307E\u305B\u3093: \u3053\u306E\u30A8\u30C7\u30A3\u30BF\u30FC\u306B\u306F\u30C7\u30D0\u30C3\u30AC\u30FC\u304C\u3042\u308A\u307E\u305B\u3093\u3002",
  macrosDisabled: "\u3053\u306E\u30C9\u30AD\u30E5\u30E1\u30F3\u30C8\u3067\u306F\u30DE\u30AF\u30ED\u304C\u7121\u52B9\u306B\u306A\u3063\u3066\u3044\u307E\u3059\u3002",
  createNeedsNewName: "\u30DE\u30AF\u30ED\u3092\u4F5C\u6210\u3059\u308B\u306B\u306F\u3001\u65B0\u3057\u3044\u30DE\u30AF\u30ED\u540D\u3092\u5165\u529B\u3057\u3066\u304F\u3060\u3055\u3044\u3002",
  invalidMacroName: "\u30DE\u30AF\u30ED\u540D\u306F\u6587\u5B57\u3067\u59CB\u3081\u3001\u6587\u5B57\u3001\u6570\u5B57\u3001\u30A2\u30F3\u30C0\u30FC\u30B9\u30B3\u30A2\u306E\u307F\u3092\u4F7F\u7528\u3057\u307E\u3059 (255 \u6587\u5B57\u4EE5\u5185)\u3002",
  deleteTitle: "\u30DE\u30AF\u30ED\u306E\u524A\u9664",
  deleteMessage: "\u30DE\u30AF\u30ED {name} \u3092\u524A\u9664\u3057\u307E\u3059\u304B?",
  optionsTitle: "\u30DE\u30AF\u30ED \u30AA\u30D7\u30B7\u30E7\u30F3",
  optionsMacro: "\u30DE\u30AF\u30ED\u540D: {name}",
  shortcutKey: "\u30B7\u30E7\u30FC\u30C8\u30AB\u30C3\u30C8 \u30AD\u30FC:",
  shortcutCtrl: "Ctrl+",
  shortcutCtrlShift: "Ctrl+Shift+",
  shortcutHint: "\u6587\u5B57\u3092 1 \u3064\u5165\u529B\u3057\u307E\u3059\u3002\u5927\u6587\u5B57\u306B\u3059\u308B\u3068 Shift \u304C\u52A0\u308F\u308A\u307E\u3059\u3002",
  invalidShortcut: "\u30B7\u30E7\u30FC\u30C8\u30AB\u30C3\u30C8 \u30AD\u30FC\u306F 1 \u6587\u5B57\u306B\u3059\u308B\u5FC5\u8981\u304C\u3042\u308A\u307E\u3059\u3002",
  cannotDeleteMacro: "\u3053\u306E\u30DE\u30AF\u30ED\u306E\u672B\u5C3E\u3092\u7279\u5B9A\u3067\u304D\u307E\u305B\u3093\u3002VBA \u30A8\u30C7\u30A3\u30BF\u30FC\u3067\u524A\u9664\u3057\u3066\u304F\u3060\u3055\u3044\u3002",
  shortcutInUse: "\u3053\u306E\u30B7\u30E7\u30FC\u30C8\u30AB\u30C3\u30C8\u306F\u4ED6\u306E\u30DE\u30AF\u30ED\u3067\u4F7F\u7528\u3055\u308C\u3066\u3044\u307E\u3059\u3002",
  editorTitle: "Visual Basic Editor",
  editorTitleProject: "Visual Basic Editor - {project}",
  toolbar: "\u6A19\u6E96",
  projectExplorer: "\u30D7\u30ED\u30B8\u30A7\u30AF\u30C8 - {project}",
  projectTree: "\u30D7\u30ED\u30B8\u30A7\u30AF\u30C8 \u30A8\u30AF\u30B9\u30D7\u30ED\u30FC\u30E9\u30FC",
  showExplorer: "\u30D7\u30ED\u30B8\u30A7\u30AF\u30C8 \u30A8\u30AF\u30B9\u30D7\u30ED\u30FC\u30E9\u30FC",
  properties: "\u30D7\u30ED\u30D1\u30C6\u30A3 - {module}",
  nameProperty: "(\u30AA\u30D6\u30B8\u30A7\u30AF\u30C8\u540D)",
  invalidModuleName: "\u30E2\u30B8\u30E5\u30FC\u30EB\u540D\u306F\u6587\u5B57\u3067\u59CB\u3081\u3001\u6587\u5B57\u3001\u6570\u5B57\u3001\u30A2\u30F3\u30C0\u30FC\u30B9\u30B3\u30A2\u306E\u307F\u3092\u4F7F\u7528\u3057\u307E\u3059 (31 \u6587\u5B57\u4EE5\u5185)\u3002",
  duplicateModuleName: "\u540D\u524D {name} \u306F\u65E2\u306B\u4F7F\u308F\u308C\u3066\u3044\u307E\u3059\u3002",
  insert: "\u633F\u5165",
  insertModule: "\u6A19\u6E96\u30E2\u30B8\u30E5\u30FC\u30EB",
  insertClassModule: "\u30AF\u30E9\u30B9 \u30E2\u30B8\u30E5\u30FC\u30EB",
  removeModule: "{module} \u306E\u89E3\u653E...",
  removeTitle: "\u30E2\u30B8\u30E5\u30FC\u30EB\u306E\u89E3\u653E",
  removeMessage: "{module} \u3092\u89E3\u653E\u3057\u307E\u3059\u304B? \u30B3\u30FC\u30C9\u306F\u524A\u9664\u3055\u308C\u307E\u3059\u3002",
  removeConfirm: "\u89E3\u653E",
  cannotRemoveDocument: "\u30C9\u30AD\u30E5\u30E1\u30F3\u30C8 \u30E2\u30B8\u30E5\u30FC\u30EB\u306F\u89E3\u653E\u3067\u304D\u307E\u305B\u3093\u3002",
  continueRun: "\u7D9A\u884C",
  stepOver: "\u30B9\u30C6\u30C3\u30D7 \u30AA\u30FC\u30D0\u30FC",
  stepOut: "\u30B9\u30C6\u30C3\u30D7 \u30A2\u30A6\u30C8",
  pauseRun: "\u4E2D\u65AD",
  toggleBreakpoint: "\u30D6\u30EC\u30FC\u30AF\u30DD\u30A4\u30F3\u30C8\u306E\u8A2D\u5B9A\u3068\u89E3\u9664",
  clearBreakpoints: "\u3059\u3079\u3066\u306E\u30D6\u30EC\u30FC\u30AF\u30DD\u30A4\u30F3\u30C8\u3092\u89E3\u9664",
  pausedAt: "{procedure} \u306E {line} \u884C\u76EE\u3067\u4E00\u6642\u505C\u6B62",
  locals: "\u30ED\u30FC\u30AB\u30EB",
  watches: "\u30A6\u30A9\u30C3\u30C1",
  callStack: "\u547C\u3073\u51FA\u3057\u5C65\u6B74",
  addWatch: "{name} \u3092\u30A6\u30A9\u30C3\u30C1\u306B\u8FFD\u52A0",
  removeWatch: "{name} \u3092\u30A6\u30A9\u30C3\u30C1\u304B\u3089\u524A\u9664",
  localName: "\u540D\u524D",
  localType: "\u578B",
  localValue: "\u5024",
  notAvailable: "\u30B9\u30B3\u30FC\u30D7\u5916",
  pauseToInspect: "\u30DE\u30AF\u30ED\u3092\u4E00\u6642\u505C\u6B62\u3059\u308B\u3068\u5909\u6570\u3092\u78BA\u8A8D\u3067\u304D\u307E\u3059\u3002",
  noWatches: "\u5F0F\u3092\u5165\u529B\u3059\u308B\u304B\u3001\u30ED\u30FC\u30AB\u30EB\u3067\u30A6\u30A9\u30C3\u30C1\u3059\u308B\u5909\u6570\u3092\u9078\u629E\u3057\u3066\u304F\u3060\u3055\u3044\u3002",
  watchExpression: "\u5F0F",
  watchPlaceholder: "\u4F8B: count > 10",
  addExpression: "\u30A6\u30A9\u30C3\u30C1\u3092\u8FFD\u52A0",
  evaluateName: "{name} \u306F\u3053\u3053\u3067\u306F\u4F7F\u7528\u3067\u304D\u307E\u305B\u3093\u3002\u9078\u629E\u3057\u305F\u30D7\u30ED\u30B7\u30FC\u30B8\u30E3\u306E\u5358\u7D14\u306A\u5909\u6570\u3068\u5B9A\u6570\u3092\u4F7F\u7528\u3057\u3066\u304F\u3060\u3055\u3044\u3002\u30D7\u30ED\u30B7\u30FC\u30B8\u30E3\u306F\u547C\u3073\u51FA\u3055\u308C\u307E\u305B\u3093\u3002",
  evaluateSyntax: "\u6709\u52B9\u306A 1 \u3064\u306E\u5F0F\u3067\u306F\u3042\u308A\u307E\u305B\u3093\u3002",
  evaluateLimit: "\u5F0F\u306E\u8A55\u4FA1\u306B\u6642\u9593\u304C\u304B\u304B\u308A\u3059\u304E\u307E\u3057\u305F\u3002",
  evaluateType: "\u7D50\u679C\u306F\u5358\u7D14\u306A\u5024\u3067\u306F\u306A\u304F\u3001\u30AA\u30D6\u30B8\u30A7\u30AF\u30C8\u307E\u305F\u306F\u914D\u5217\u3067\u3059\u3002",
  evaluateError: "\u30A8\u30E9\u30FC {number}: {description}",
  incompleteSnapshot: "\u547C\u3073\u51FA\u3057\u5C65\u6B74\u307E\u305F\u306F\u5909\u6570\u306E\u4E00\u90E8\u306E\u307F\u304C\u8868\u793A\u3055\u308C\u3066\u3044\u307E\u3059\u3002",
  deferredAt: "{procedure} \u306E {line} \u884C\u76EE\u3067\u4E2D\u65AD\u304C\u8981\u6C42\u3055\u308C\u307E\u3057\u305F\u3002",
  breakpointSet: "{module} \u306E {line} \u884C\u76EE\u306B\u30D6\u30EC\u30FC\u30AF\u30DD\u30A4\u30F3\u30C8\u3092\u8A2D\u5B9A\u3057\u307E\u3057\u305F\u3002",
  breakpointRemoved: "{module} \u306E {line} \u884C\u76EE\u306E\u30D6\u30EC\u30FC\u30AF\u30DD\u30A4\u30F3\u30C8\u3092\u89E3\u9664\u3057\u307E\u3057\u305F\u3002",
  breakpoints: "\u30D6\u30EC\u30FC\u30AF\u30DD\u30A4\u30F3\u30C8",
  breakpoint: "\u30D6\u30EC\u30FC\u30AF\u30DD\u30A4\u30F3\u30C8",
  breakpointAt: "{module}\u3001{line} \u884C\u76EE",
  removeBreakpoint: "{module} \u306E {line} \u884C\u76EE\u306E\u30D6\u30EC\u30FC\u30AF\u30DD\u30A4\u30F3\u30C8\u3092\u524A\u9664",
  noBreakpoints: "\u30D6\u30EC\u30FC\u30AF\u30DD\u30A4\u30F3\u30C8\u306F\u3042\u308A\u307E\u305B\u3093\u3002\u30B3\u30FC\u30C9\u884C\u3067 F9 \u30AD\u30FC\u3092\u62BC\u3059\u3068\u8A2D\u5B9A\u3067\u304D\u307E\u3059\u3002",
  breakpointCondition: "\u4E00\u6642\u505C\u6B62\u3059\u308B\u6761\u4EF6",
  conditionFor: "{module} \u306E {line} \u884C\u76EE\u306E\u6761\u4EF6",
  conditionPlaceholder: "\u5E38\u306B\u4E00\u6642\u505C\u6B62",
  editCondition: "\u30D6\u30EC\u30FC\u30AF\u30DD\u30A4\u30F3\u30C8\u306E\u6761\u4EF6\u3092\u7DE8\u96C6",
  conditionFailed: "{line} \u884C\u76EE\u306E\u6761\u4EF6\u3092\u78BA\u8A8D\u3067\u304D\u306A\u304B\u3063\u305F\u305F\u3081\u3001\u30DE\u30AF\u30ED\u3092\u4E00\u6642\u505C\u6B62\u3057\u307E\u3057\u305F\u3002{reason}",
  evaluateFrame: "\u30D7\u30ED\u30B7\u30FC\u30B8\u30E3\u306F\u65E2\u306B\u7D42\u4E86\u3057\u3066\u3044\u307E\u3057\u305F\u3002",
  evaluateStatement: "\u30DE\u30AF\u30ED\u306E\u4E00\u6642\u505C\u6B62\u4E2D\u3001\u3053\u306E\u30A6\u30A3\u30F3\u30C9\u30A6\u3067\u306F\u5024\u306E\u51FA\u529B\u306E\u307F\u53EF\u80FD\u3067\u3059\u3002? \u3068\u5F0F\u3092\u4F7F\u7528\u3057\u3066\u304F\u3060\u3055\u3044\u3002",
  runSub: "Sub \u306E\u5B9F\u884C",
  runShortcut: "Sub \u306E\u5B9F\u884C (F5)",
  reset: "\u30EA\u30BB\u30C3\u30C8",
  undo: "\u5143\u306B\u623B\u3059",
  redo: "\u3084\u308A\u76F4\u3057",
  find: "\u691C\u7D22",
  replace: "\u7F6E\u63DB",
  procedure: "\u30D7\u30ED\u30B7\u30FC\u30B8\u30E3",
  declarations: "(Declarations)",
  object: "\u30AA\u30D6\u30B8\u30A7\u30AF\u30C8",
  general: "(General)",
  codePane: "{module} (\u30B3\u30FC\u30C9)",
  codeHint: "Esc \u30AD\u30FC\u3092\u62BC\u3057\u3066\u304B\u3089 Tab \u30AD\u30FC\u3092\u62BC\u3059\u3068\u3001\u30B3\u30FC\u30C9\u304B\u3089\u79FB\u52D5\u3057\u307E\u3059\u3002",
  position: "\u884C {line}\u3001\u5217 {column}",
  noModule: "\u30D7\u30ED\u30B8\u30A7\u30AF\u30C8 \u30A8\u30AF\u30B9\u30D7\u30ED\u30FC\u30E9\u30FC\u3067\u30E2\u30B8\u30E5\u30FC\u30EB\u3092\u9078\u3076\u3068\u3001\u305D\u306E\u30B3\u30FC\u30C9\u304C\u8868\u793A\u3055\u308C\u307E\u3059\u3002",
  lockedTitle: "\u30D7\u30ED\u30B8\u30A7\u30AF\u30C8\u306F\u8868\u793A\u3067\u304D\u307E\u305B\u3093",
  lockedMessage: "\u3053\u306E VBA \u30D7\u30ED\u30B8\u30A7\u30AF\u30C8\u306F\u30ED\u30C3\u30AF\u3055\u308C\u3066\u3044\u307E\u3059\u3002\u30E2\u30B8\u30E5\u30FC\u30EB\u306E\u8868\u793A\u3084\u5909\u66F4\u306F\u3067\u304D\u307E\u305B\u3093\u3002",
  readOnly: "\u8AAD\u307F\u53D6\u308A\u5C02\u7528: \u30B3\u30FC\u30C9\u306F\u5909\u66F4\u3067\u304D\u307E\u305B\u3093\u3002",
  running: "\u5B9F\u884C\u4E2D",
  kindStandard: "\u6A19\u6E96\u30E2\u30B8\u30E5\u30FC\u30EB",
  kindClass: "\u30AF\u30E9\u30B9 \u30E2\u30B8\u30E5\u30FC\u30EB",
  kindDocument: "\u30C9\u30AD\u30E5\u30E1\u30F3\u30C8",
  kindForm: "\u30E6\u30FC\u30B6\u30FC \u30D5\u30A9\u30FC\u30E0",
  basicTitle: "Basic \u30E2\u30B8\u30E5\u30FC\u30EB\u306E\u9078\u629E",
  basicCopyTitle: "ODS \u306E\u30B3\u30D4\u30FC\u3092\u4FDD\u5B58",
  basicCopyIntro: "\u6B8B\u3059 Basic \u30E2\u30B8\u30E5\u30FC\u30EB\u3092\u9078\u629E\u3057\u3066\u304F\u3060\u3055\u3044\u3002\u4FE1\u983C\u3067\u304D\u308B\u30B3\u30FC\u30C9\u306E\u307F\u3092\u542B\u3081\u3066\u304F\u3060\u3055\u3044\u3002\u307B\u304B\u306E\u30B9\u30AF\u30EA\u30D7\u30C8\u3001\u30A4\u30D9\u30F3\u30C8\u306E\u5272\u308A\u5F53\u3066\u3001\u30C0\u30A4\u30A2\u30ED\u30B0\u306F\u9664\u5916\u3055\u308C\u307E\u3059\u3002\u30D6\u30C3\u30AF\u306E\u4E00\u90E8\u306E\u6A5F\u80FD\u304C\u5931\u308F\u308C\u308B\u5834\u5408\u304C\u3042\u308A\u307E\u3059\u3002\u5143\u306E\u30D5\u30A1\u30A4\u30EB\u306F\u958B\u3044\u305F\u307E\u307E\u306B\u306A\u308A\u307E\u3059\u3002",
  basicCopyNone: "\u30DE\u30AF\u30ED\u306A\u3057\u3067\u4FDD\u5B58",
  basicCopySelected: "\u9078\u629E\u3057\u305F\u30DE\u30AF\u30ED\u3092\u542B\u3081\u3066\u4FDD\u5B58",
  basicIntro: "\u88DC\u52A9\u30E2\u30B8\u30E5\u30FC\u30EB\u3092\u542B\u3081\u3001\u3053\u306E\u30C9\u30AD\u30E5\u30E1\u30F3\u30C8\u306B\u5FC5\u8981\u306A\u30E2\u30B8\u30E5\u30FC\u30EB\u3092\u9078\u629E\u3057\u3066\u304F\u3060\u3055\u3044\u3002\u30DE\u30AF\u30ED\u3092\u6709\u52B9\u306B\u3059\u308B\u524D\u306B\u30B3\u30FC\u30C9\u3092\u78BA\u8A8D\u3067\u304D\u307E\u3059\u3002",
  basicNext: "\u7D9A\u884C",
  basicEmpty: "\u3053\u306E\u30C9\u30AD\u30E5\u30E1\u30F3\u30C8\u306B\u5BFE\u5FDC\u3059\u308B Basic \u30E2\u30B8\u30E5\u30FC\u30EB\u304C\u3042\u308A\u307E\u305B\u3093\u3002",
  basicUnavailable: "\u9078\u629E\u3057\u305F Basic \u30E2\u30B8\u30E5\u30FC\u30EB\u3092\u958B\u3051\u307E\u305B\u3093\u3067\u3057\u305F\u3002\u540D\u524D\u304C\u91CD\u8907\u3057\u306A\u3044\u30ED\u30FC\u30AB\u30EB\u30E2\u30B8\u30E5\u30FC\u30EB\u306E\u307F\u3092\u9078\u629E\u3057\u3066\u304F\u3060\u3055\u3044\u3002",
  basicReadOnly: "\u30A4\u30F3\u30DD\u30FC\u30C8\u3057\u305F Basic \u30B3\u30FC\u30C9\u306F\u8AAD\u307F\u53D6\u308A\u5C02\u7528\u3067\u3059\u3002\u30C9\u30AD\u30E5\u30E1\u30F3\u30C8\u3092\u5909\u66F4\u3057\u3066\u3082\u5143\u306E\u30DE\u30AF\u30ED\u306F\u5909\u66F4\u3055\u308C\u307E\u305B\u3093\u3002",
  basicTrust: "\u9078\u629E\u3057\u305F\u30E2\u30B8\u30E5\u30FC\u30EB\uFF08{modules}\uFF09\u3092\u4FE1\u983C\u3067\u304D\u308B\u5834\u5408\u306B\u306E\u307F\u6709\u52B9\u306B\u3057\u3066\u304F\u3060\u3055\u3044\u3002",
  findWhat: "\u691C\u7D22\u3059\u308B\u6587\u5B57\u5217:",
  replaceWith: "\u7F6E\u63DB\u5F8C\u306E\u6587\u5B57\u5217:",
  findNext: "\u6B21\u3092\u691C\u7D22",
  findPrevious: "\u524D\u3092\u691C\u7D22",
  replaceAll: "\u3059\u3079\u3066\u7F6E\u63DB",
  matchCase: "\u5927\u6587\u5B57\u3068\u5C0F\u6587\u5B57\u3092\u533A\u5225\u3059\u308B",
  wholeWord: "\u5B8C\u5168\u306B\u4E00\u81F4\u3059\u308B\u5358\u8A9E\u3060\u3051\u3092\u691C\u7D22\u3059\u308B",
  closeFind: "\u691C\u7D22\u3092\u9589\u3058\u308B",
  matchCount: "{current} / {total}",
  noMatches: "\u4E00\u81F4\u306A\u3057",
  replacedCount: "{count} \u4EF6\u7F6E\u63DB\u3057\u307E\u3057\u305F",
  immediate: "\u30A4\u30DF\u30C7\u30A3\u30A8\u30A4\u30C8",
  clearImmediate: "\u30A4\u30DF\u30C7\u30A3\u30A8\u30A4\u30C8 \u30A6\u30A3\u30F3\u30C9\u30A6\u3092\u30AF\u30EA\u30A2",
  errorList: "\u30A8\u30E9\u30FC",
  noProblems: "\u554F\u984C\u306F\u898B\u3064\u304B\u308A\u307E\u305B\u3093\u3067\u3057\u305F\u3002",
  problemAt: "{line} \u884C\u3001{column} \u5217",
  severityError: "\u30A8\u30E9\u30FC",
  severityWarning: "\u8B66\u544A",
  severityInfo: "\u60C5\u5831",
  moreProblems: "\u307B\u304B\u306B {count} \u4EF6\u306E\u554F\u984C\u304C\u3042\u308A\u307E\u3059 (\u4E00\u89A7\u306B\u306F\u8868\u793A\u3055\u308C\u307E\u305B\u3093)\u3002",
  immediateInput: "\u30A4\u30DF\u30C7\u30A3\u30A8\u30A4\u30C8 \u30B9\u30C6\u30FC\u30C8\u30E1\u30F3\u30C8",
  immediatePlaceholder: "\u30B9\u30C6\u30FC\u30C8\u30E1\u30F3\u30C8\u3001\u307E\u305F\u306F ? \u3068\u5F0F\u3092\u5165\u529B\u3057\u3066 Enter \u30AD\u30FC\u3092\u62BC\u3057\u307E\u3059\u3002Shift+Enter \u3067\u884C\u3092\u8FFD\u52A0\u3057\u307E\u3059\u3002",
  resizeExplorer: "\u30D7\u30ED\u30B8\u30A7\u30AF\u30C8 \u30A8\u30AF\u30B9\u30D7\u30ED\u30FC\u30E9\u30FC\u306E\u30B5\u30A4\u30BA\u3092\u5909\u66F4",
  resizeBottom: "\u4E0B\u90E8\u30A6\u30A3\u30F3\u30C9\u30A6\u306E\u30B5\u30A4\u30BA\u3092\u5909\u66F4",
  hidePanel: "\u30A6\u30A3\u30F3\u30C9\u30A6\u3092\u975E\u8868\u793A",
  showPanel: "\u30A6\u30A3\u30F3\u30C9\u30A6\u3092\u8868\u793A",
  securityWarning: "\u30BB\u30AD\u30E5\u30EA\u30C6\u30A3\u306E\u8B66\u544A",
  securityRisk: "\u30BB\u30AD\u30E5\u30EA\u30C6\u30A3 \u30EA\u30B9\u30AF",
  trustDisabled: "\u30DE\u30AF\u30ED\u304C\u7121\u52B9\u306B\u3055\u308C\u307E\u3057\u305F\u3002",
  trustSigned: "\u30DE\u30AF\u30ED\u304C\u7121\u52B9\u306B\u3055\u308C\u307E\u3057\u305F\u3002\u3053\u306E\u30D7\u30ED\u30B8\u30A7\u30AF\u30C8\u306F {publisher} \u306B\u3088\u3063\u3066\u7F72\u540D\u3055\u308C\u3066\u3044\u307E\u3059\u304C\u3001\u4FE1\u983C\u3055\u308C\u3066\u3044\u307E\u305B\u3093\u3002",
  trustSignedUnknown: "\u30DE\u30AF\u30ED\u304C\u7121\u52B9\u306B\u3055\u308C\u307E\u3057\u305F\u3002\u3053\u306E\u30D7\u30ED\u30B8\u30A7\u30AF\u30C8\u306F\u7F72\u540D\u3055\u308C\u3066\u3044\u307E\u3059\u304C\u3001\u767A\u884C\u5143\u304C\u4FE1\u983C\u3055\u308C\u3066\u3044\u307E\u305B\u3093\u3002",
  trustSuspicious: "\u3053\u306E VBA \u30D7\u30ED\u30B8\u30A7\u30AF\u30C8\u306F\u5B89\u5168\u3067\u306A\u3044\u53EF\u80FD\u6027\u304C\u3042\u308B\u305F\u3081\u3001\u30DE\u30AF\u30ED\u3092\u6709\u52B9\u306B\u3067\u304D\u307E\u305B\u3093\u3002",
  trustInternet: "\u3053\u306E\u30D5\u30A1\u30A4\u30EB\u306F\u4FE1\u983C\u3055\u308C\u3066\u3044\u306A\u3044\u30BD\u30FC\u30B9\u304B\u3089\u53D6\u5F97\u3055\u308C\u305F\u305F\u3081\u3001\u30DE\u30AF\u30ED\u304C\u30D6\u30ED\u30C3\u30AF\u3055\u308C\u3066\u3044\u307E\u3059\u3002",
  dismissMacroWarning: "\u30DE\u30AF\u30ED\u306E\u8B66\u544A\u3092\u9589\u3058\u308B",
  enableContent: "\u30B3\u30F3\u30C6\u30F3\u30C4\u306E\u6709\u52B9\u5316",
  details: "\u8A73\u7D30",
  autoExecTitle: "\u81EA\u52D5\u7684\u306B\u5B9F\u884C\u3055\u308C\u308B\u3082\u306E",
  autoExecIntro: "\u30B3\u30F3\u30C6\u30F3\u30C4\u3092\u6709\u52B9\u306B\u3059\u308B\u3068\u3001\u6B21\u306E\u30D7\u30ED\u30B7\u30FC\u30B8\u30E3\u304C\u3059\u3050\u306B\u5B9F\u884C\u3055\u308C\u307E\u3059:",
  autoExecNone: "\u30B3\u30F3\u30C6\u30F3\u30C4\u3092\u6709\u52B9\u306B\u3057\u3066\u3082\u3001\u81EA\u52D5\u7684\u306B\u5B9F\u884C\u3055\u308C\u308B\u3082\u306E\u306F\u3042\u308A\u307E\u305B\u3093\u3002",
  sessionNote: "\u3053\u306E\u74B0\u5883\u3067\u306F VBA \u304B\u3089\u30C9\u30AD\u30E5\u30E1\u30F3\u30C8 \u30AA\u30D6\u30B8\u30A7\u30AF\u30C8\u3092\u4F7F\u7528\u3067\u304D\u307E\u305B\u3093\u3002",
  macrosOff: "\u3053\u306E\u30A2\u30D7\u30EA\u3067\u306F\u30DE\u30AF\u30ED\u304C\u30AA\u30D5\u306B\u306A\u3063\u3066\u3044\u307E\u3059\u3002",
  enableToRun: "\u30DE\u30AF\u30ED\u306F\u7121\u52B9\u306B\u306A\u3063\u3066\u3044\u307E\u3059\u3002\u5B9F\u884C\u3059\u308B\u306B\u306F\u3001\u30E1\u30C3\u30BB\u30FC\u30B8 \u30D0\u30FC\u306E [\u30B3\u30F3\u30C6\u30F3\u30C4\u306E\u6709\u52B9\u5316] \u3092\u9078\u629E\u3057\u3066\u304F\u3060\u3055\u3044\u3002",
  projectLocked: "\u30D7\u30ED\u30B8\u30A7\u30AF\u30C8\u306F\u30ED\u30C3\u30AF\u3055\u308C\u3066\u3044\u307E\u3059\u3002",
  projectUntrusted: "\u3053\u306E\u30D5\u30A1\u30A4\u30EB\u306B\u306F\u3001\u30D5\u30A1\u30A4\u30EB\u306E\u7A2E\u985E\u304C\u5BA3\u8A00\u3057\u3066\u3044\u306A\u3044 VBA \u30B3\u30FC\u30C9\u304C\u542B\u307E\u308C\u3066\u3044\u308B\u305F\u3081\u3001\u305D\u306E\u30B3\u30FC\u30C9\u306F\u8868\u793A\u3082\u5B9F\u884C\u3082\u3055\u308C\u307E\u305B\u3093\u3002",
  projectUnreadable: "VBA \u30D7\u30ED\u30B8\u30A7\u30AF\u30C8\u3092\u8AAD\u307F\u53D6\u308C\u306A\u304B\u3063\u305F\u305F\u3081\u3001\u30DE\u30AF\u30ED\u3092\u8868\u793A\u307E\u305F\u306F\u5B9F\u884C\u3067\u304D\u307E\u305B\u3093\u3002",
  errorTitle: "Microsoft Visual Basic",
  runtimeError: "\u5B9F\u884C\u6642\u30A8\u30E9\u30FC '{number}':\n\n{description}",
  compileError: "\u30B3\u30F3\u30D1\u30A4\u30EB \u30A8\u30E9\u30FC:\n\n{description}",
  runStopped: "\u30DE\u30AF\u30ED\u306F\u505C\u6B62\u3055\u308C\u307E\u3057\u305F: {message}",
  editFailed: "\u5909\u66F4\u3067\u304D\u307E\u305B\u3093\u3067\u3057\u305F: {message}",
  groupObjectsExcel: "Microsoft Excel Objects",
  groupObjectsWord: "Microsoft Word Objects",
  groupObjectsPowerPoint: "Microsoft PowerPoint Objects",
  groupObjectsVisio: "Visio Objects",
  groupForms: "\u30D5\u30A9\u30FC\u30E0",
  groupModules: "\u6A19\u6E96\u30E2\u30B8\u30E5\u30FC\u30EB",
  groupClassModules: "\u30AF\u30E9\u30B9 \u30E2\u30B8\u30E5\u30FC\u30EB",
  saveMacrosTitle: "\u30DE\u30AF\u30ED\u3092\u4FDD\u6301\u3057\u307E\u3059\u304B?",
  saveMacrosMessage: "\u3053\u306E\u30D5\u30A1\u30A4\u30EB\u306B\u306F VBA \u30D7\u30ED\u30B8\u30A7\u30AF\u30C8\u304C\u542B\u307E\u308C\u308B\u3088\u3046\u306B\u306A\u308A\u307E\u3057\u305F\u304C\u3001\u73FE\u5728\u306E\u30D5\u30A1\u30A4\u30EB\u306E\u7A2E\u985E\u3067\u306F\u4FDD\u5B58\u3067\u304D\u307E\u305B\u3093\u3002\u30DE\u30AF\u30ED\u6709\u52B9\u30D5\u30A1\u30A4\u30EB (.{extension}) \u3068\u3057\u3066\u4FDD\u5B58\u3057\u307E\u3059\u304B?",
  noticeSignaturesRemoved: "VBA \u30D7\u30ED\u30B8\u30A7\u30AF\u30C8\u304C\u5909\u66F4\u3055\u308C\u305F\u305F\u3081\u3001\u30C7\u30B8\u30BF\u30EB\u7F72\u540D\u306F\u524A\u9664\u3055\u308C\u307E\u3057\u305F\u3002",
  noticeMacroEnabled: "\u30D5\u30A1\u30A4\u30EB\u306F\u30DE\u30AF\u30ED\u6709\u52B9\u30D5\u30A1\u30A4\u30EB (.{extension}) \u3068\u3057\u3066\u4FDD\u5B58\u3055\u308C\u307E\u3057\u305F\u3002",
  noticeMacrosDropped: "\u30D5\u30A1\u30A4\u30EB\u306F\u30DE\u30AF\u30ED\u306A\u3057\u3067\u4FDD\u5B58\u3055\u308C\u307E\u3057\u305F\u3002",
  saveCancelled: "\u4FDD\u5B58\u3092\u30AD\u30E3\u30F3\u30BB\u30EB\u3057\u307E\u3057\u305F\u3002\u30DE\u30AF\u30ED\u306F\u958B\u3044\u3066\u3044\u308B\u30C9\u30AD\u30E5\u30E1\u30F3\u30C8\u306B\u6B8B\u3063\u3066\u3044\u307E\u3059\u3002",
  ...chunkJRDBDVHA_cjs.MACRO_SECURITY_COPY["ja"],
  iconCritical: "\u30A8\u30E9\u30FC",
  iconQuestion: "\u8CEA\u554F",
  iconExclamation: "\u8B66\u544A",
  iconInformation: "\u60C5\u5831",
  defaultTitle: "Visual Basic"
};

// src/vba/strings/ko.ts
var vbaStringsKo = {
  ok: "\uD655\uC778",
  cancel: "\uCDE8\uC18C",
  close: "\uB2EB\uAE30",
  abort: "\uC911\uB2E8",
  retry: "\uB2E4\uC2DC \uC2DC\uB3C4",
  ignore: "\uBB34\uC2DC",
  yes: "\uC608",
  no: "\uC544\uB2C8\uC694",
  macrosTitle: "\uB9E4\uD06C\uB85C",
  macroName: "\uB9E4\uD06C\uB85C \uC774\uB984:",
  macroList: "\uB9E4\uD06C\uB85C",
  macrosIn: "\uB9E4\uD06C\uB85C \uC704\uCE58:",
  description: "\uC124\uBA85",
  run: "\uC2E4\uD589",
  stepInto: "\uD55C \uB2E8\uACC4\uC529 \uCF54\uB4DC \uC2E4\uD589",
  edit: "\uD3B8\uC9D1",
  create: "\uB9CC\uB4E4\uAE30",
  delete: "\uC0AD\uC81C",
  options: "\uC635\uC158...",
  noMacros: "\uC5EC\uAE30\uC5D0\uB294 \uB9E4\uD06C\uB85C\uAC00 \uC5C6\uC2B5\uB2C8\uB2E4.",
  noDescription: "\uC124\uBA85\uC774 \uC5C6\uC2B5\uB2C8\uB2E4.",
  stepIntoUnavailable: "\uD55C \uB2E8\uACC4\uC529 \uCF54\uB4DC \uC2E4\uD589\uC744 \uC0AC\uC6A9\uD560 \uC218 \uC5C6\uC2B5\uB2C8\uB2E4. \uC774 \uD3B8\uC9D1\uAE30\uC5D0\uB294 \uB514\uBC84\uAC70\uAC00 \uC5C6\uC2B5\uB2C8\uB2E4.",
  macrosDisabled: "\uC774 \uBB38\uC11C\uC5D0\uC11C\uB294 \uB9E4\uD06C\uB85C\uB97C \uC0AC\uC6A9\uD560 \uC218 \uC5C6\uC2B5\uB2C8\uB2E4.",
  createNeedsNewName: "\uB9E4\uD06C\uB85C\uB97C \uB9CC\uB4E4\uB824\uBA74 \uC0C8 \uB9E4\uD06C\uB85C \uC774\uB984\uC744 \uC785\uB825\uD558\uC138\uC694.",
  invalidMacroName: "\uB9E4\uD06C\uB85C \uC774\uB984\uC740 \uBB38\uC790\uB85C \uC2DC\uC791\uD558\uACE0 \uBB38\uC790, \uC22B\uC790, \uBC11\uC904\uB9CC \uC0AC\uC6A9\uD569\uB2C8\uB2E4(\uCD5C\uB300 255\uC790).",
  deleteTitle: "\uB9E4\uD06C\uB85C \uC0AD\uC81C",
  deleteMessage: "{name} \uB9E4\uD06C\uB85C\uB97C \uC0AD\uC81C\uD558\uC2DC\uACA0\uC2B5\uB2C8\uAE4C?",
  optionsTitle: "\uB9E4\uD06C\uB85C \uC635\uC158",
  optionsMacro: "\uB9E4\uD06C\uB85C \uC774\uB984: {name}",
  shortcutKey: "\uBC14\uB85C \uAC00\uAE30 \uD0A4:",
  shortcutCtrl: "Ctrl+",
  shortcutCtrlShift: "Ctrl+Shift+",
  shortcutHint: "\uBB38\uC790 \uD558\uB098\uB97C \uC785\uB825\uD558\uC138\uC694. \uB300\uBB38\uC790\uB97C \uC785\uB825\uD558\uBA74 Shift\uAC00 \uCD94\uAC00\uB429\uB2C8\uB2E4.",
  invalidShortcut: "\uBC14\uB85C \uAC00\uAE30 \uD0A4\uB294 \uBB38\uC790 \uD558\uB098\uC5EC\uC57C \uD569\uB2C8\uB2E4.",
  cannotDeleteMacro: "\uC774 \uB9E4\uD06C\uB85C\uC758 \uB05D\uC744 \uD655\uC778\uD560 \uC218 \uC5C6\uC2B5\uB2C8\uB2E4. VBA \uD3B8\uC9D1\uAE30\uB97C \uC5F4\uC5B4 \uC0AD\uC81C\uD558\uC138\uC694.",
  shortcutInUse: "\uB2E4\uB978 \uB9E4\uD06C\uB85C\uC5D0\uC11C \uC774\uBBF8 \uC774 \uBC14\uB85C \uAC00\uAE30 \uD0A4\uB97C \uC0AC\uC6A9\uD558\uACE0 \uC788\uC2B5\uB2C8\uB2E4.",
  editorTitle: "Visual Basic \uD3B8\uC9D1\uAE30",
  editorTitleProject: "Visual Basic \uD3B8\uC9D1\uAE30 - {project}",
  toolbar: "\uD45C\uC900",
  projectExplorer: "\uD504\uB85C\uC81D\uD2B8 - {project}",
  projectTree: "\uD504\uB85C\uC81D\uD2B8 \uD0D0\uC0C9\uAE30",
  showExplorer: "\uD504\uB85C\uC81D\uD2B8 \uD0D0\uC0C9\uAE30",
  properties: "\uC18D\uC131 - {module}",
  nameProperty: "(\uC774\uB984)",
  invalidModuleName: "\uBAA8\uB4C8 \uC774\uB984\uC740 \uBB38\uC790\uB85C \uC2DC\uC791\uD558\uACE0 \uBB38\uC790, \uC22B\uC790, \uBC11\uC904\uB9CC \uC0AC\uC6A9\uD569\uB2C8\uB2E4(\uCD5C\uB300 31\uC790).",
  duplicateModuleName: "{name} \uC774\uB984\uC740 \uC774\uBBF8 \uC0AC\uC6A9 \uC911\uC785\uB2C8\uB2E4.",
  insert: "\uC0BD\uC785",
  insertModule: "\uBAA8\uB4C8",
  insertClassModule: "\uD074\uB798\uC2A4 \uBAA8\uB4C8",
  removeModule: "{module} \uC81C\uAC70...",
  removeTitle: "\uBAA8\uB4C8 \uC81C\uAC70",
  removeMessage: "{module}\uC744(\uB97C) \uC81C\uAC70\uD558\uC2DC\uACA0\uC2B5\uB2C8\uAE4C? \uCF54\uB4DC\uAC00 \uC0AD\uC81C\uB429\uB2C8\uB2E4.",
  removeConfirm: "\uC81C\uAC70",
  cannotRemoveDocument: "\uBB38\uC11C \uBAA8\uB4C8\uC740 \uC81C\uAC70\uD560 \uC218 \uC5C6\uC2B5\uB2C8\uB2E4.",
  continueRun: "\uACC4\uC18D",
  stepOver: "\uD504\uB85C\uC2DC\uC800 \uB2E8\uC704 \uC2E4\uD589",
  stepOut: "\uD504\uB85C\uC2DC\uC800 \uB098\uAC00\uAE30",
  pauseRun: "\uC911\uB2E8",
  toggleBreakpoint: "\uC911\uB2E8\uC810 \uC124\uC815/\uD574\uC81C",
  clearBreakpoints: "\uBAA8\uB4E0 \uC911\uB2E8\uC810 \uC9C0\uC6B0\uAE30",
  pausedAt: "{procedure}\uC758 {line}\uD589\uC5D0\uC11C \uC77C\uC2DC \uC911\uC9C0\uB428",
  locals: "\uC9C0\uC5ED \uBCC0\uC218",
  watches: "\uC870\uC0AC\uC2DD",
  callStack: "\uD638\uCD9C \uC2A4\uD0DD",
  addWatch: "{name} \uC870\uC0AC\uC2DD \uCD94\uAC00",
  removeWatch: "{name} \uC870\uC0AC\uC2DD \uC81C\uAC70",
  localName: "\uC774\uB984",
  localType: "\uD615\uC2DD",
  localValue: "\uAC12",
  notAvailable: "\uBC94\uC704 \uBC16",
  pauseToInspect: "\uB9E4\uD06C\uB85C\uB97C \uC77C\uC2DC \uC911\uC9C0\uD558\uC5EC \uBCC0\uC218\uB97C \uD655\uC778\uD558\uC138\uC694.",
  noWatches: "\uC2DD\uC744 \uC785\uB825\uD558\uAC70\uB098 \uC9C0\uC5ED \uBCC0\uC218\uC5D0\uC11C \uC870\uC0AC\uD560 \uBCC0\uC218\uB97C \uC120\uD0DD\uD558\uC138\uC694.",
  watchExpression: "\uC2DD",
  watchPlaceholder: "\uC608: count > 10",
  addExpression: "\uC870\uC0AC\uC2DD \uCD94\uAC00",
  evaluateName: "\uC5EC\uAE30\uC5D0\uC11C\uB294 {name}\uC744(\uB97C) \uC0AC\uC6A9\uD560 \uC218 \uC5C6\uC2B5\uB2C8\uB2E4. \uC120\uD0DD\uD55C \uD504\uB85C\uC2DC\uC800\uC758 \uB2E8\uC21C \uBCC0\uC218\uC640 \uC0C1\uC218\uB97C \uC0AC\uC6A9\uD558\uC138\uC694. \uD504\uB85C\uC2DC\uC800\uB294 \uD638\uCD9C\uB418\uC9C0 \uC54A\uC2B5\uB2C8\uB2E4.",
  evaluateSyntax: "\uC62C\uBC14\uB978 \uB2E8\uC77C \uC2DD\uC774 \uC544\uB2D9\uB2C8\uB2E4.",
  evaluateLimit: "\uC2DD\uC744 \uACC4\uC0B0\uD558\uB294 \uB370 \uC2DC\uAC04\uC774 \uB108\uBB34 \uC624\uB798 \uAC78\uB838\uC2B5\uB2C8\uB2E4.",
  evaluateType: "\uACB0\uACFC\uAC00 \uB2E8\uC21C \uAC12\uC774 \uC544\uB2C8\uB77C \uAC1C\uCCB4 \uB610\uB294 \uBC30\uC5F4\uC785\uB2C8\uB2E4.",
  evaluateError: "\uC624\uB958 {number}: {description}",
  incompleteSnapshot: "\uD638\uCD9C \uC2A4\uD0DD \uB610\uB294 \uBCC0\uC218\uC758 \uC77C\uBD80\uB9CC \uD45C\uC2DC\uB429\uB2C8\uB2E4.",
  deferredAt: "{procedure}\uC758 {line}\uD589\uC5D0\uC11C \uC911\uB2E8\uC744 \uC694\uCCAD\uD588\uC2B5\uB2C8\uB2E4.",
  breakpointSet: "{module}\uC758 {line}\uD589\uC5D0 \uC911\uB2E8\uC810\uC744 \uC124\uC815\uD588\uC2B5\uB2C8\uB2E4.",
  breakpointRemoved: "{module}\uC758 {line}\uD589\uC5D0\uC11C \uC911\uB2E8\uC810\uC744 \uC81C\uAC70\uD588\uC2B5\uB2C8\uB2E4.",
  breakpoints: "\uC911\uB2E8\uC810",
  breakpoint: "\uC911\uB2E8\uC810",
  breakpointAt: "{module}, {line}\uD589",
  removeBreakpoint: "{module}\uC758 {line}\uD589\uC5D0\uC11C \uC911\uB2E8\uC810 \uC81C\uAC70",
  noBreakpoints: "\uC124\uC815\uB41C \uC911\uB2E8\uC810\uC774 \uC5C6\uC2B5\uB2C8\uB2E4. \uCF54\uB4DC \uC904\uC5D0\uC11C F9 \uD0A4\uB97C \uB20C\uB7EC \uC124\uC815\uD558\uC138\uC694.",
  breakpointCondition: "\uC77C\uC2DC \uC911\uC9C0 \uC870\uAC74",
  conditionFor: "{module}, {line}\uD589\uC758 \uC870\uAC74",
  conditionPlaceholder: "\uD56D\uC0C1 \uC77C\uC2DC \uC911\uC9C0",
  editCondition: "\uC911\uB2E8\uC810 \uC870\uAC74 \uD3B8\uC9D1",
  conditionFailed: "{line}\uD589\uC758 \uC870\uAC74\uC744 \uD655\uC778\uD560 \uC218 \uC5C6\uC5B4 \uB9E4\uD06C\uB85C\uB97C \uC77C\uC2DC \uC911\uC9C0\uD588\uC2B5\uB2C8\uB2E4. {reason}",
  evaluateFrame: "\uD504\uB85C\uC2DC\uC800\uAC00 \uC774\uBBF8 \uB05D\uB0AC\uC2B5\uB2C8\uB2E4.",
  evaluateStatement: "\uB9E4\uD06C\uB85C\uAC00 \uC77C\uC2DC \uC911\uC9C0\uB41C \uB3D9\uC548 \uC774 \uCC3D\uC5D0\uC11C\uB294 \uAC12\uB9CC \uCD9C\uB825\uD560 \uC218 \uC788\uC2B5\uB2C8\uB2E4. ?\uC640 \uC2DD\uC744 \uC0AC\uC6A9\uD558\uC138\uC694.",
  runSub: "Sub \uC2E4\uD589",
  runShortcut: "Sub \uC2E4\uD589 (F5)",
  reset: "\uC7AC\uC124\uC815",
  undo: "\uC2E4\uD589 \uCDE8\uC18C",
  redo: "\uB2E4\uC2DC \uC2E4\uD589",
  find: "\uCC3E\uAE30",
  replace: "\uBC14\uAFB8\uAE30",
  procedure: "\uD504\uB85C\uC2DC\uC800",
  declarations: "(\uC120\uC5B8)",
  object: "\uAC1C\uCCB4",
  general: "(\uC77C\uBC18)",
  codePane: "{module} (\uCF54\uB4DC)",
  codeHint: "\uCF54\uB4DC\uC5D0\uC11C \uB098\uAC00\uB824\uBA74 Esc \uD0A4\uB97C \uB204\uB978 \uB2E4\uC74C Tab \uD0A4\uB97C \uB204\uB974\uC138\uC694.",
  position: "\uC904 {line}, \uC5F4 {column}",
  noModule: "\uD504\uB85C\uC81D\uD2B8 \uD0D0\uC0C9\uAE30\uC5D0\uC11C \uBAA8\uB4C8\uC744 \uC120\uD0DD\uD558\uBA74 \uD574\uB2F9 \uCF54\uB4DC\uAC00 \uD45C\uC2DC\uB429\uB2C8\uB2E4.",
  lockedTitle: "\uD504\uB85C\uC81D\uD2B8\uB97C \uBCFC \uC218 \uC5C6\uC74C",
  lockedMessage: "\uC774 VBA \uD504\uB85C\uC81D\uD2B8\uB294 \uC7A0\uACA8 \uC788\uC2B5\uB2C8\uB2E4. \uBAA8\uB4C8\uC744 \uBCF4\uAC70\uB098 \uBCC0\uACBD\uD560 \uC218 \uC5C6\uC2B5\uB2C8\uB2E4.",
  readOnly: "\uC77D\uAE30 \uC804\uC6A9: \uCF54\uB4DC\uB97C \uBCC0\uACBD\uD560 \uC218 \uC5C6\uC2B5\uB2C8\uB2E4.",
  running: "\uC2E4\uD589 \uC911",
  kindStandard: "\uBAA8\uB4C8",
  kindClass: "\uD074\uB798\uC2A4 \uBAA8\uB4C8",
  kindDocument: "\uBB38\uC11C",
  kindForm: "\uC0AC\uC6A9\uC790 \uC815\uC758 \uD3FC",
  basicTitle: "Basic \uBAA8\uB4C8 \uC120\uD0DD",
  basicCopyTitle: "ODS \uC0AC\uBCF8 \uC800\uC7A5",
  basicCopyIntro: "\uC720\uC9C0\uD560 Basic \uBAA8\uB4C8\uC744 \uC120\uD0DD\uD558\uC138\uC694. \uC2E0\uB8B0\uD560 \uC218 \uC788\uB294 \uCF54\uB4DC\uB9CC \uD3EC\uD568\uD558\uC138\uC694. \uB2E4\uB978 \uC2A4\uD06C\uB9BD\uD2B8, \uC774\uBCA4\uD2B8 \uC5F0\uACB0 \uBC0F \uB300\uD654 \uC0C1\uC790\uB294 \uC0AC\uBCF8\uC5D0\uC11C \uC81C\uC678\uB429\uB2C8\uB2E4. \uD1B5\uD569 \uBB38\uC11C\uC758 \uC77C\uBD80 \uAE30\uB2A5\uC774 \uC190\uC2E4\uB420 \uC218 \uC788\uC2B5\uB2C8\uB2E4. \uC6D0\uBCF8\uC740 \uC5F4\uB9B0 \uC0C1\uD0DC\uB85C \uC720\uC9C0\uB429\uB2C8\uB2E4.",
  basicCopyNone: "\uB9E4\uD06C\uB85C \uC5C6\uC774 \uC800\uC7A5",
  basicCopySelected: "\uC120\uD0DD\uD55C \uB9E4\uD06C\uB85C\uC640 \uD568\uAED8 \uC800\uC7A5",
  basicIntro: "\uBCF4\uC870 \uBAA8\uB4C8\uC744 \uD3EC\uD568\uD558\uC5EC \uBB38\uC11C\uC5D0 \uD544\uC694\uD55C \uBAA8\uB4C8\uC744 \uC120\uD0DD\uD558\uC138\uC694. \uB9E4\uD06C\uB85C\uB97C \uC0AC\uC6A9\uD558\uAE30 \uC804\uC5D0 \uCF54\uB4DC\uB97C \uD655\uC778\uD560 \uC218 \uC788\uC2B5\uB2C8\uB2E4.",
  basicNext: "\uACC4\uC18D",
  basicEmpty: "\uC774 \uBB38\uC11C\uC5D0 \uC9C0\uC6D0\uB418\uB294 Basic \uBAA8\uB4C8\uC774 \uC5C6\uC2B5\uB2C8\uB2E4.",
  basicUnavailable: "\uC120\uD0DD\uD55C Basic \uBAA8\uB4C8\uC744 \uC5F4 \uC218 \uC5C6\uC2B5\uB2C8\uB2E4. \uC774\uB984\uC774 \uC911\uBCF5\uB418\uC9C0 \uC54A\uB294 \uB85C\uCEEC \uBAA8\uB4C8\uB9CC \uC120\uD0DD\uD558\uC138\uC694.",
  basicReadOnly: "\uAC00\uC838\uC628 Basic \uCF54\uB4DC\uB294 \uC77D\uAE30 \uC804\uC6A9\uC785\uB2C8\uB2E4. \uBB38\uC11C\uB97C \uBCC0\uACBD\uD574\uB3C4 \uC6D0\uBCF8 \uB9E4\uD06C\uB85C\uB294 \uBC14\uB00C\uC9C0 \uC54A\uC2B5\uB2C8\uB2E4.",
  basicTrust: "\uC120\uD0DD\uD55C \uBAA8\uB4C8({modules})\uC744 \uC2E0\uB8B0\uD558\uB294 \uACBD\uC6B0\uC5D0\uB9CC \uC0AC\uC6A9\uD558\uC138\uC694.",
  findWhat: "\uCC3E\uC744 \uB0B4\uC6A9:",
  replaceWith: "\uBC14\uAFC0 \uB0B4\uC6A9:",
  findNext: "\uB2E4\uC74C \uCC3E\uAE30",
  findPrevious: "\uC774\uC804 \uCC3E\uAE30",
  replaceAll: "\uBAA8\uB450 \uBC14\uAFB8\uAE30",
  matchCase: "\uB300/\uC18C\uBB38\uC790 \uAD6C\uBD84",
  wholeWord: "\uB2E8\uC5B4 \uB2E8\uC704\uB85C",
  closeFind: "\uCC3E\uAE30 \uB2EB\uAE30",
  matchCount: "{current}/{total}",
  noMatches: "\uC77C\uCE58 \uD56D\uBAA9 \uC5C6\uC74C",
  replacedCount: "{count}\uAC1C \uBC14\uAFC8",
  immediate: "\uC9C1\uC811 \uC2E4\uD589",
  clearImmediate: "\uC9C1\uC811 \uC2E4\uD589 \uCC3D \uC9C0\uC6B0\uAE30",
  errorList: "\uC624\uB958",
  noProblems: "\uBB38\uC81C\uAC00 \uC5C6\uC2B5\uB2C8\uB2E4.",
  problemAt: "{line}\uC904, {column}\uC5F4",
  severityError: "\uC624\uB958",
  severityWarning: "\uACBD\uACE0",
  severityInfo: "\uC815\uBCF4",
  moreProblems: "{count}\uAC1C\uC758 \uBB38\uC81C\uAC00 \uB354 \uC788\uC9C0\uB9CC \uD45C\uC2DC\uB418\uC9C0 \uC54A\uC2B5\uB2C8\uB2E4.",
  immediateInput: "\uC9C1\uC811 \uC2E4\uD589 \uBB38",
  immediatePlaceholder: "\uBB38\uC744 \uC785\uB825\uD558\uAC70\uB098 ?\uC640 \uC2DD\uC744 \uC785\uB825\uD55C \uB2E4\uC74C Enter \uD0A4\uB97C \uB204\uB974\uC138\uC694. Shift+Enter\uB85C \uC904\uC744 \uCD94\uAC00\uD569\uB2C8\uB2E4.",
  resizeExplorer: "\uD504\uB85C\uC81D\uD2B8 \uD0D0\uC0C9\uAE30 \uD06C\uAE30 \uC870\uC815",
  resizeBottom: "\uC544\uB798\uCABD \uCC3D \uD06C\uAE30 \uC870\uC815",
  hidePanel: "\uCC3D \uC228\uAE30\uAE30",
  showPanel: "\uCC3D \uD45C\uC2DC",
  securityWarning: "\uBCF4\uC548 \uACBD\uACE0",
  securityRisk: "\uBCF4\uC548 \uC704\uD5D8",
  trustDisabled: "\uB9E4\uD06C\uB85C\uB97C \uC0AC\uC6A9\uD560 \uC218 \uC5C6\uB3C4\uB85D \uC124\uC815\uD588\uC2B5\uB2C8\uB2E4.",
  trustSigned: "\uB9E4\uD06C\uB85C\uB97C \uC0AC\uC6A9\uD560 \uC218 \uC5C6\uB3C4\uB85D \uC124\uC815\uD588\uC2B5\uB2C8\uB2E4. \uC774 \uD504\uB85C\uC81D\uD2B8\uB294 {publisher}\uC774(\uAC00) \uC11C\uBA85\uD588\uC9C0\uB9CC \uC2E0\uB8B0\uD560 \uC218 \uC5C6\uB294 \uAC8C\uC2DC\uC790\uC785\uB2C8\uB2E4.",
  trustSignedUnknown: "\uB9E4\uD06C\uB85C\uB97C \uC0AC\uC6A9\uD560 \uC218 \uC5C6\uB3C4\uB85D \uC124\uC815\uD588\uC2B5\uB2C8\uB2E4. \uC774 \uD504\uB85C\uC81D\uD2B8\uB294 \uC11C\uBA85\uB418\uC5C8\uC9C0\uB9CC \uAC8C\uC2DC\uC790\uB97C \uC2E0\uB8B0\uD560 \uC218 \uC5C6\uC2B5\uB2C8\uB2E4.",
  trustSuspicious: "\uC774 VBA \uD504\uB85C\uC81D\uD2B8\uB294 \uC548\uC804\uD558\uC9C0 \uC54A\uC740 \uAC83\uC73C\uB85C \uBCF4\uC5EC \uB9E4\uD06C\uB85C\uB97C \uC0AC\uC6A9\uD558\uB3C4\uB85D \uC124\uC815\uD560 \uC218 \uC5C6\uC2B5\uB2C8\uB2E4.",
  trustInternet: "\uC774 \uD30C\uC77C\uC740 \uC2E0\uB8B0\uD560 \uC218 \uC5C6\uB294 \uC6D0\uBCF8\uC5D0\uC11C \uC654\uC73C\uBBC0\uB85C \uB9E4\uD06C\uB85C\uAC00 \uCC28\uB2E8\uB418\uC5C8\uC2B5\uB2C8\uB2E4.",
  dismissMacroWarning: "\uB9E4\uD06C\uB85C \uACBD\uACE0 \uB2EB\uAE30",
  enableContent: "\uCF58\uD150\uCE20 \uC0AC\uC6A9",
  details: "\uC138\uBD80 \uC815\uBCF4",
  autoExecTitle: "\uC790\uB3D9\uC73C\uB85C \uC2E4\uD589\uB418\uB294 \uD56D\uBAA9",
  autoExecIntro: "\uCF58\uD150\uCE20\uB97C \uC0AC\uC6A9\uD558\uB3C4\uB85D \uC124\uC815\uD558\uBA74 \uB2E4\uC74C \uD504\uB85C\uC2DC\uC800\uAC00 \uBC14\uB85C \uC2E4\uD589\uB429\uB2C8\uB2E4.",
  autoExecNone: "\uCF58\uD150\uCE20\uB97C \uC0AC\uC6A9\uD558\uB3C4\uB85D \uC124\uC815\uD574\uB3C4 \uC790\uB3D9\uC73C\uB85C \uC2E4\uD589\uB418\uB294 \uD56D\uBAA9\uC740 \uC5C6\uC2B5\uB2C8\uB2E4.",
  sessionNote: "\uC774 \uD658\uACBD\uC5D0\uC11C\uB294 VBA\uC5D0 \uBB38\uC11C \uAC1C\uCCB4\uB97C \uC81C\uACF5\uD558\uC9C0 \uC54A\uC2B5\uB2C8\uB2E4.",
  macrosOff: "\uC774 \uC571\uC5D0\uC11C\uB294 \uB9E4\uD06C\uB85C\uAC00 \uAEBC\uC838 \uC788\uC2B5\uB2C8\uB2E4.",
  enableToRun: "\uB9E4\uD06C\uB85C\uB97C \uC0AC\uC6A9\uD560 \uC218 \uC5C6\uC2B5\uB2C8\uB2E4. \uC2E4\uD589\uD558\uB824\uBA74 \uBA54\uC2DC\uC9C0 \uD45C\uC2DC\uC904\uC5D0\uC11C [\uCF58\uD150\uCE20 \uC0AC\uC6A9]\uC744 \uC120\uD0DD\uD558\uC138\uC694.",
  projectLocked: "\uD504\uB85C\uC81D\uD2B8\uAC00 \uC7A0\uACA8 \uC788\uC2B5\uB2C8\uB2E4.",
  projectUntrusted: "\uC774 \uD30C\uC77C\uC5D0\uB294 \uD30C\uC77C \uD615\uC2DD\uC774 \uC120\uC5B8\uD558\uC9C0 \uC54A\uC740 VBA \uCF54\uB4DC\uAC00 \uC788\uC73C\uBBC0\uB85C \uC774 \uCF54\uB4DC\uB294 \uD45C\uC2DC\uB418\uAC70\uB098 \uC2E4\uD589\uB418\uC9C0 \uC54A\uC2B5\uB2C8\uB2E4.",
  projectUnreadable: "VBA \uD504\uB85C\uC81D\uD2B8\uB97C \uC77D\uC744 \uC218 \uC5C6\uC73C\uBBC0\uB85C \uB9E4\uD06C\uB85C\uB97C \uD45C\uC2DC\uD558\uAC70\uB098 \uC2E4\uD589\uD560 \uC218 \uC5C6\uC2B5\uB2C8\uB2E4.",
  errorTitle: "Microsoft Visual Basic",
  runtimeError: "\uB7F0\uD0C0\uC784 \uC624\uB958 '{number}':\n\n{description}",
  compileError: "\uCEF4\uD30C\uC77C \uC624\uB958:\n\n{description}",
  runStopped: "\uB9E4\uD06C\uB85C\uAC00 \uC911\uC9C0\uB418\uC5C8\uC2B5\uB2C8\uB2E4: {message}",
  editFailed: "\uBCC0\uACBD\uD560 \uC218 \uC5C6\uC2B5\uB2C8\uB2E4: {message}",
  groupObjectsExcel: "Microsoft Excel \uAC1C\uCCB4",
  groupObjectsWord: "Microsoft Word \uAC1C\uCCB4",
  groupObjectsPowerPoint: "Microsoft PowerPoint \uAC1C\uCCB4",
  groupObjectsVisio: "Visio \uAC1C\uCCB4",
  groupForms: "\uD3FC",
  groupModules: "\uBAA8\uB4C8",
  groupClassModules: "\uD074\uB798\uC2A4 \uBAA8\uB4C8",
  saveMacrosTitle: "\uB9E4\uD06C\uB85C\uB97C \uC720\uC9C0\uD558\uC2DC\uACA0\uC2B5\uB2C8\uAE4C?",
  saveMacrosMessage: "\uC774\uC81C \uC774 \uD30C\uC77C\uC5D0 VBA \uD504\uB85C\uC81D\uD2B8\uAC00 \uC788\uC9C0\uB9CC \uD604\uC7AC \uD30C\uC77C \uD615\uC2DD\uC73C\uB85C\uB294 \uC800\uC7A5\uD560 \uC218 \uC5C6\uC2B5\uB2C8\uB2E4. \uB9E4\uD06C\uB85C \uC0AC\uC6A9 \uD30C\uC77C(.{extension})\uB85C \uC800\uC7A5\uD558\uC2DC\uACA0\uC2B5\uB2C8\uAE4C?",
  noticeSignaturesRemoved: "VBA \uD504\uB85C\uC81D\uD2B8\uAC00 \uBCC0\uACBD\uB418\uC5B4 \uB514\uC9C0\uD138 \uC11C\uBA85\uC774 \uC81C\uAC70\uB418\uC5C8\uC2B5\uB2C8\uB2E4.",
  noticeMacroEnabled: "\uD30C\uC77C\uC774 \uB9E4\uD06C\uB85C \uC0AC\uC6A9 \uD30C\uC77C(.{extension})\uB85C \uC800\uC7A5\uB418\uC5C8\uC2B5\uB2C8\uB2E4.",
  noticeMacrosDropped: "\uD30C\uC77C\uC774 \uB9E4\uD06C\uB85C \uC5C6\uC774 \uC800\uC7A5\uB418\uC5C8\uC2B5\uB2C8\uB2E4.",
  saveCancelled: "\uC800\uC7A5\uC774 \uCDE8\uC18C\uB418\uC5C8\uC2B5\uB2C8\uB2E4. \uC5F4\uB824 \uC788\uB294 \uBB38\uC11C\uC5D0 \uB9E4\uD06C\uB85C\uAC00 \uB0A8\uC544 \uC788\uC2B5\uB2C8\uB2E4.",
  ...chunkJRDBDVHA_cjs.MACRO_SECURITY_COPY["ko"],
  iconCritical: "\uC624\uB958",
  iconQuestion: "\uC9C8\uBB38",
  iconExclamation: "\uACBD\uACE0",
  iconInformation: "\uC815\uBCF4",
  defaultTitle: "Visual Basic"
};

// src/vba/strings/zh-CN.ts
var vbaStringsZhCN = {
  ok: "\u786E\u5B9A",
  cancel: "\u53D6\u6D88",
  close: "\u5173\u95ED",
  abort: "\u4E2D\u6B62",
  retry: "\u91CD\u8BD5",
  ignore: "\u5FFD\u7565",
  yes: "\u662F",
  no: "\u5426",
  macrosTitle: "\u5B8F",
  macroName: "\u5B8F\u540D:",
  macroList: "\u5B8F",
  macrosIn: "\u4F4D\u7F6E:",
  description: "\u8BF4\u660E",
  run: "\u6267\u884C",
  stepInto: "\u5355\u6B65\u6267\u884C",
  edit: "\u7F16\u8F91",
  create: "\u521B\u5EFA",
  delete: "\u5220\u9664",
  options: "\u9009\u9879...",
  noMacros: "\u6B64\u5904\u6CA1\u6709\u5B8F\u3002",
  noDescription: "\u6CA1\u6709\u8BF4\u660E\u3002",
  stepIntoUnavailable: "\u65E0\u6CD5\u5355\u6B65\u6267\u884C: \u6B64\u7F16\u8F91\u5668\u6CA1\u6709\u8C03\u8BD5\u5668\u3002",
  macrosDisabled: "\u6B64\u6587\u6863\u4E2D\u7684\u5B8F\u5DF2\u88AB\u7981\u7528\u3002",
  createNeedsNewName: "\u952E\u5165\u65B0\u7684\u5B8F\u540D\u4EE5\u521B\u5EFA\u5B8F\u3002",
  invalidMacroName: "\u5B8F\u540D\u5FC5\u987B\u4EE5\u5B57\u6BCD\u5F00\u5934\uFF0C\u53EA\u80FD\u5305\u542B\u5B57\u6BCD\u3001\u6570\u5B57\u548C\u4E0B\u5212\u7EBF (\u6700\u591A 255 \u4E2A\u5B57\u7B26)\u3002",
  deleteTitle: "\u5220\u9664\u5B8F",
  deleteMessage: "\u662F\u5426\u5220\u9664\u5B8F {name}?",
  optionsTitle: "\u5B8F\u9009\u9879",
  optionsMacro: "\u5B8F\u540D: {name}",
  shortcutKey: "\u5FEB\u6377\u952E:",
  shortcutCtrl: "Ctrl+",
  shortcutCtrlShift: "Ctrl+Shift+",
  shortcutHint: "\u952E\u5165\u4E00\u4E2A\u5B57\u6BCD\u3002\u5927\u5199\u5B57\u6BCD\u4F1A\u52A0\u4E0A Shift\u3002",
  invalidShortcut: "\u5FEB\u6377\u952E\u5FC5\u987B\u662F\u5355\u4E2A\u5B57\u6BCD\u3002",
  cannotDeleteMacro: "\u65E0\u6CD5\u786E\u5B9A\u6B64\u5B8F\u7684\u7ED3\u675F\u4F4D\u7F6E\u3002\u8BF7\u6253\u5F00 VBA \u7F16\u8F91\u5668\u5C06\u5176\u5220\u9664\u3002",
  shortcutInUse: "\u5176\u4ED6\u5B8F\u5DF2\u4F7F\u7528\u6B64\u5FEB\u6377\u952E\u3002",
  editorTitle: "Visual Basic \u7F16\u8F91\u5668",
  editorTitleProject: "Visual Basic \u7F16\u8F91\u5668 - {project}",
  toolbar: "\u6807\u51C6",
  projectExplorer: "\u5DE5\u7A0B - {project}",
  projectTree: "\u5DE5\u7A0B\u8D44\u6E90\u7BA1\u7406\u5668",
  showExplorer: "\u5DE5\u7A0B\u8D44\u6E90\u7BA1\u7406\u5668",
  properties: "\u5C5E\u6027 - {module}",
  nameProperty: "(\u540D\u79F0)",
  invalidModuleName: "\u6A21\u5757\u540D\u5FC5\u987B\u4EE5\u5B57\u6BCD\u5F00\u5934\uFF0C\u53EA\u80FD\u5305\u542B\u5B57\u6BCD\u3001\u6570\u5B57\u548C\u4E0B\u5212\u7EBF (\u6700\u591A 31 \u4E2A\u5B57\u7B26)\u3002",
  duplicateModuleName: "\u540D\u79F0 {name} \u5DF2\u88AB\u4F7F\u7528\u3002",
  insert: "\u63D2\u5165",
  insertModule: "\u6A21\u5757",
  insertClassModule: "\u7C7B\u6A21\u5757",
  removeModule: "\u79FB\u9664 {module}...",
  removeTitle: "\u79FB\u9664\u6A21\u5757",
  removeMessage: "\u662F\u5426\u79FB\u9664 {module}? \u5176\u4EE3\u7801\u5C06\u88AB\u5220\u9664\u3002",
  removeConfirm: "\u79FB\u9664",
  cannotRemoveDocument: "\u65E0\u6CD5\u79FB\u9664\u6587\u6863\u6A21\u5757\u3002",
  continueRun: "\u7EE7\u7EED",
  stepOver: "\u9010\u8FC7\u7A0B",
  stepOut: "\u8DF3\u51FA",
  pauseRun: "\u4E2D\u65AD",
  toggleBreakpoint: "\u5207\u6362\u65AD\u70B9",
  clearBreakpoints: "\u6E05\u9664\u6240\u6709\u65AD\u70B9",
  pausedAt: "\u5728 {procedure} \u7B2C {line} \u884C\u6682\u505C",
  locals: "\u672C\u5730\u53D8\u91CF",
  watches: "\u76D1\u89C6",
  callStack: "\u8C03\u7528\u5806\u6808",
  addWatch: "\u76D1\u89C6 {name}",
  removeWatch: "\u79FB\u9664\u5BF9 {name} \u7684\u76D1\u89C6",
  localName: "\u540D\u79F0",
  localType: "\u7C7B\u578B",
  localValue: "\u503C",
  notAvailable: "\u8D85\u51FA\u8303\u56F4",
  pauseToInspect: "\u6682\u505C\u5B8F\u4EE5\u68C0\u67E5\u53D8\u91CF\u3002",
  noWatches: "\u952E\u5165\u8868\u8FBE\u5F0F\uFF0C\u6216\u4ECE\u672C\u5730\u53D8\u91CF\u4E2D\u9009\u62E9\u8981\u76D1\u89C6\u7684\u53D8\u91CF\u3002",
  watchExpression: "\u8868\u8FBE\u5F0F",
  watchPlaceholder: "\u4F8B\u5982\uFF1Acount > 10",
  addExpression: "\u6DFB\u52A0\u76D1\u89C6",
  evaluateName: "{name} \u5728\u6B64\u5904\u4E0D\u53EF\u7528\u3002\u8BF7\u4F7F\u7528\u6240\u9009\u8FC7\u7A0B\u7684\u7B80\u5355\u53D8\u91CF\u548C\u5E38\u91CF\u3002\u4E0D\u4F1A\u8C03\u7528\u4EFB\u4F55\u8FC7\u7A0B\u3002",
  evaluateSyntax: "\u8FD9\u4E0D\u662F\u4E00\u4E2A\u6709\u6548\u7684\u8868\u8FBE\u5F0F\u3002",
  evaluateLimit: "\u8868\u8FBE\u5F0F\u8BA1\u7B97\u65F6\u95F4\u8FC7\u957F\u3002",
  evaluateType: "\u7ED3\u679C\u662F\u5BF9\u8C61\u6216\u6570\u7EC4\uFF0C\u800C\u4E0D\u662F\u7B80\u5355\u503C\u3002",
  evaluateError: "\u9519\u8BEF {number}\uFF1A{description}",
  incompleteSnapshot: "\u4EC5\u663E\u793A\u90E8\u5206\u8C03\u7528\u5806\u6808\u6216\u53D8\u91CF\u3002",
  deferredAt: "\u5DF2\u5728 {procedure} \u7B2C {line} \u884C\u8BF7\u6C42\u4E2D\u65AD\u3002",
  breakpointSet: "\u5DF2\u5728 {module} \u7B2C {line} \u884C\u8BBE\u7F6E\u65AD\u70B9\u3002",
  breakpointRemoved: "\u5DF2\u79FB\u9664 {module} \u7B2C {line} \u884C\u7684\u65AD\u70B9\u3002",
  breakpoints: "\u65AD\u70B9",
  breakpoint: "\u65AD\u70B9",
  breakpointAt: "{module}\uFF0C\u7B2C {line} \u884C",
  removeBreakpoint: "\u79FB\u9664 {module} \u7B2C {line} \u884C\u7684\u65AD\u70B9",
  noBreakpoints: "\u672A\u8BBE\u7F6E\u65AD\u70B9\u3002\u5728\u4EE3\u7801\u884C\u4E0A\u6309 F9 \u53EF\u8BBE\u7F6E\u65AD\u70B9\u3002",
  breakpointCondition: "\u4EC5\u5728\u6EE1\u8DB3\u4EE5\u4E0B\u6761\u4EF6\u65F6\u6682\u505C",
  conditionFor: "{module} \u7B2C {line} \u884C\u7684\u6761\u4EF6",
  conditionPlaceholder: "\u59CB\u7EC8\u6682\u505C",
  editCondition: "\u7F16\u8F91\u65AD\u70B9\u6761\u4EF6",
  conditionFailed: "\u65E0\u6CD5\u68C0\u67E5\u7B2C {line} \u884C\u7684\u6761\u4EF6\uFF0C\u56E0\u6B64\u5B8F\u5DF2\u6682\u505C\u3002{reason}",
  evaluateFrame: "\u8BE5\u8FC7\u7A0B\u5DF2\u7ECF\u7ED3\u675F\u3002",
  evaluateStatement: "\u5B8F\u6682\u505C\u65F6\uFF0C\u6B64\u7A97\u53E3\u53EA\u80FD\u8F93\u51FA\u503C\u3002\u8BF7\u4F7F\u7528 ? \u548C\u8868\u8FBE\u5F0F\u3002",
  runSub: "\u8FD0\u884C\u5B50\u8FC7\u7A0B",
  runShortcut: "\u8FD0\u884C\u5B50\u8FC7\u7A0B (F5)",
  reset: "\u91CD\u65B0\u8BBE\u7F6E",
  undo: "\u64A4\u6D88",
  redo: "\u91CD\u505A",
  find: "\u67E5\u627E",
  replace: "\u66FF\u6362",
  procedure: "\u8FC7\u7A0B",
  declarations: "(\u58F0\u660E)",
  object: "\u5BF9\u8C61",
  general: "(\u901A\u7528)",
  codePane: "{module} (\u4EE3\u7801)",
  codeHint: "\u6309 Esc \u952E\uFF0C\u7136\u540E\u6309 Tab \u952E\u79BB\u5F00\u4EE3\u7801\u3002",
  position: "\u884C {line}\uFF0C\u5217 {column}",
  noModule: "\u5728\u5DE5\u7A0B\u8D44\u6E90\u7BA1\u7406\u5668\u4E2D\u9009\u62E9\u4E00\u4E2A\u6A21\u5757\u4EE5\u67E5\u770B\u5176\u4EE3\u7801\u3002",
  lockedTitle: "\u5DE5\u7A0B\u4E0D\u53EF\u67E5\u770B",
  lockedMessage: "\u6B64 VBA \u5DE5\u7A0B\u5DF2\u9501\u5B9A\u3002\u65E0\u6CD5\u67E5\u770B\u6216\u66F4\u6539\u5176\u6A21\u5757\u3002",
  readOnly: "\u53EA\u8BFB: \u65E0\u6CD5\u66F4\u6539\u4EE3\u7801\u3002",
  running: "\u6B63\u5728\u8FD0\u884C",
  kindStandard: "\u6A21\u5757",
  kindClass: "\u7C7B\u6A21\u5757",
  kindDocument: "\u6587\u6863",
  kindForm: "\u7528\u6237\u7A97\u4F53",
  basicTitle: "\u9009\u62E9 Basic \u6A21\u5757",
  basicCopyTitle: "\u4FDD\u5B58 ODS \u526F\u672C",
  basicCopyIntro: "\u8BF7\u9009\u62E9\u8981\u4FDD\u7559\u7684 Basic \u6A21\u5757\u3002\u8BF7\u4EC5\u5305\u542B\u4F60\u4FE1\u4EFB\u7684\u4EE3\u7801\u3002\u526F\u672C\u5C06\u7701\u7565\u5176\u4ED6\u811A\u672C\u3001\u4E8B\u4EF6\u7ED1\u5B9A\u548C\u5BF9\u8BDD\u6846\u3002\u5DE5\u4F5C\u7C3F\u7684\u90E8\u5206\u529F\u80FD\u53EF\u80FD\u4F1A\u4E22\u5931\u3002\u539F\u6587\u4EF6\u5C06\u4FDD\u6301\u6253\u5F00\u72B6\u6001\u3002",
  basicCopyNone: "\u4FDD\u5B58\u65F6\u4E0D\u5305\u542B\u5B8F",
  basicCopySelected: "\u4FDD\u5B58\u5E76\u5305\u542B\u6240\u9009\u5B8F",
  basicIntro: "\u8BF7\u9009\u62E9\u6587\u6863\u6240\u9700\u7684\u6A21\u5757\uFF0C\u5305\u62EC\u8F85\u52A9\u6A21\u5757\u3002\u542F\u7528\u5B8F\u4E4B\u524D\u53EF\u4EE5\u67E5\u770B\u4EE3\u7801\u3002",
  basicNext: "\u7EE7\u7EED",
  basicEmpty: "\u6B64\u6587\u6863\u4E2D\u6CA1\u6709\u53D7\u652F\u6301\u7684 Basic \u6A21\u5757\u3002",
  basicUnavailable: "\u65E0\u6CD5\u6253\u5F00\u9009\u5B9A\u7684 Basic \u6A21\u5757\u3002\u8BF7\u53EA\u9009\u62E9\u540D\u79F0\u4E0D\u91CD\u590D\u7684\u672C\u5730\u6A21\u5757\u3002",
  basicReadOnly: "\u5BFC\u5165\u7684 Basic \u6E90\u4EE3\u7801\u4E3A\u53EA\u8BFB\u3002\u66F4\u6539\u6587\u6863\u4E0D\u4F1A\u4FEE\u6539\u539F\u59CB\u5B8F\u3002",
  basicTrust: "\u4EC5\u5728\u4FE1\u4EFB\u9009\u5B9A\u6A21\u5757 ({modules}) \u65F6\u542F\u7528\u5B8F\u3002",
  findWhat: "\u67E5\u627E\u5185\u5BB9:",
  replaceWith: "\u66FF\u6362\u4E3A:",
  findNext: "\u67E5\u627E\u4E0B\u4E00\u4E2A",
  findPrevious: "\u67E5\u627E\u4E0A\u4E00\u4E2A",
  replaceAll: "\u5168\u90E8\u66FF\u6362",
  matchCase: "\u533A\u5206\u5927\u5C0F\u5199",
  wholeWord: "\u5168\u5B57\u5339\u914D",
  closeFind: "\u5173\u95ED\u67E5\u627E",
  matchCount: "\u7B2C {current} \u4E2A\uFF0C\u5171 {total} \u4E2A",
  noMatches: "\u65E0\u5339\u914D\u9879",
  replacedCount: "\u5DF2\u66FF\u6362 {count} \u5904",
  immediate: "\u7ACB\u5373\u7A97\u53E3",
  clearImmediate: "\u6E05\u9664\u7ACB\u5373\u7A97\u53E3",
  errorList: "\u9519\u8BEF",
  noProblems: "\u672A\u53D1\u73B0\u95EE\u9898\u3002",
  problemAt: "\u7B2C {line} \u884C\uFF0C\u7B2C {column} \u5217",
  severityError: "\u9519\u8BEF",
  severityWarning: "\u8B66\u544A",
  severityInfo: "\u4FE1\u606F",
  moreProblems: "\u8FD8\u6709 {count} \u4E2A\u95EE\u9898\u672A\u5217\u51FA\u3002",
  immediateInput: "\u7ACB\u5373\u8BED\u53E5",
  immediatePlaceholder: "\u952E\u5165\u8BED\u53E5\uFF0C\u6216\u952E\u5165 ? \u548C\u8868\u8FBE\u5F0F\uFF0C\u7136\u540E\u6309 Enter\u3002\u6309 Shift+Enter \u53EF\u6DFB\u52A0\u4E00\u884C\u3002",
  resizeExplorer: "\u8C03\u6574\u5DE5\u7A0B\u8D44\u6E90\u7BA1\u7406\u5668\u7684\u5927\u5C0F",
  resizeBottom: "\u8C03\u6574\u5E95\u90E8\u7A97\u683C\u7684\u5927\u5C0F",
  hidePanel: "\u9690\u85CF\u7A97\u683C",
  showPanel: "\u663E\u793A\u7A97\u683C",
  securityWarning: "\u5B89\u5168\u8B66\u544A",
  securityRisk: "\u5B89\u5168\u98CE\u9669",
  trustDisabled: "\u5B8F\u5DF2\u88AB\u7981\u7528\u3002",
  trustSigned: "\u5B8F\u5DF2\u88AB\u7981\u7528\u3002\u6B64\u5DE5\u7A0B\u7531 {publisher} \u7B7E\u540D\uFF0C\u4F46\u8BE5\u53D1\u5E03\u8005\u4E0D\u53D7\u4FE1\u4EFB\u3002",
  trustSignedUnknown: "\u5B8F\u5DF2\u88AB\u7981\u7528\u3002\u6B64\u5DE5\u7A0B\u5DF2\u7B7E\u540D\uFF0C\u4F46\u5176\u53D1\u5E03\u8005\u4E0D\u53D7\u4FE1\u4EFB\u3002",
  trustSuspicious: "\u6B64 VBA \u5DE5\u7A0B\u770B\u8D77\u6765\u4E0D\u5B89\u5168\uFF0C\u56E0\u6B64\u65E0\u6CD5\u542F\u7528\u5176\u5B8F\u3002",
  trustInternet: "\u7531\u4E8E\u6B64\u6587\u4EF6\u6765\u81EA\u4E0D\u53D7\u4FE1\u4EFB\u7684\u6765\u6E90\uFF0C\u5B8F\u5DF2\u88AB\u963B\u6B62\u3002",
  dismissMacroWarning: "\u5173\u95ED\u5B8F\u8B66\u544A",
  enableContent: "\u542F\u7528\u5185\u5BB9",
  details: "\u8BE6\u7EC6\u4FE1\u606F",
  autoExecTitle: "\u81EA\u52A8\u8FD0\u884C\u7684\u5185\u5BB9",
  autoExecIntro: "\u542F\u7528\u5185\u5BB9\u4F1A\u7ACB\u5373\u8FD0\u884C\u4EE5\u4E0B\u8FC7\u7A0B:",
  autoExecNone: "\u542F\u7528\u5185\u5BB9\u65F6\u4E0D\u4F1A\u81EA\u52A8\u8FD0\u884C\u4EFB\u4F55\u5185\u5BB9\u3002",
  sessionNote: "\u6B64\u73AF\u5883\u4E0D\u5411 VBA \u63D0\u4F9B\u6587\u6863\u5BF9\u8C61\u3002",
  macrosOff: "\u6B64\u5E94\u7528\u5DF2\u5173\u95ED\u5B8F\u3002",
  enableToRun: "\u5B8F\u5DF2\u88AB\u7981\u7528\u3002\u8BF7\u5728\u6D88\u606F\u680F\u4E2D\u9009\u62E9\u201C\u542F\u7528\u5185\u5BB9\u201D\u4EE5\u8FD0\u884C\u5B8F\u3002",
  projectLocked: "\u5DE5\u7A0B\u5DF2\u9501\u5B9A\u3002",
  projectUntrusted: "\u6B64\u6587\u4EF6\u5305\u542B\u5176\u6587\u4EF6\u7C7B\u578B\u672A\u58F0\u660E\u7684 VBA \u4EE3\u7801,\u56E0\u6B64\u8BE5\u4EE3\u7801\u6C38\u8FDC\u4E0D\u4F1A\u663E\u793A\u6216\u8FD0\u884C\u3002",
  projectUnreadable: "\u65E0\u6CD5\u8BFB\u53D6 VBA \u5DE5\u7A0B,\u56E0\u6B64\u65E0\u6CD5\u663E\u793A\u6216\u8FD0\u884C\u5176\u4E2D\u7684\u5B8F\u3002",
  errorTitle: "Microsoft Visual Basic",
  runtimeError: "\u8FD0\u884C\u65F6\u9519\u8BEF '{number}':\n\n{description}",
  compileError: "\u7F16\u8BD1\u9519\u8BEF:\n\n{description}",
  runStopped: "\u5B8F\u5DF2\u505C\u6B62:{message}",
  editFailed: "\u65E0\u6CD5\u8FDB\u884C\u6B64\u66F4\u6539:{message}",
  groupObjectsExcel: "Microsoft Excel \u5BF9\u8C61",
  groupObjectsWord: "Microsoft Word \u5BF9\u8C61",
  groupObjectsPowerPoint: "Microsoft PowerPoint \u5BF9\u8C61",
  groupObjectsVisio: "Visio \u5BF9\u8C61",
  groupForms: "\u7A97\u4F53",
  groupModules: "\u6A21\u5757",
  groupClassModules: "\u7C7B\u6A21\u5757",
  saveMacrosTitle: "\u4FDD\u7559\u5B8F?",
  saveMacrosMessage: "\u6B64\u6587\u4EF6\u73B0\u5728\u5305\u542B VBA \u5DE5\u7A0B,\u800C\u5176\u5F53\u524D\u6587\u4EF6\u7C7B\u578B\u65E0\u6CD5\u4FDD\u5B58\u5B83\u3002\u662F\u5426\u53E6\u5B58\u4E3A\u542F\u7528\u5B8F\u7684\u6587\u4EF6(.{extension})?",
  noticeSignaturesRemoved: "VBA \u5DE5\u7A0B\u5DF2\u66F4\u6539,\u56E0\u6B64\u5DF2\u5220\u9664\u5176\u6570\u5B57\u7B7E\u540D\u3002",
  noticeMacroEnabled: "\u6587\u4EF6\u5DF2\u4FDD\u5B58\u4E3A\u542F\u7528\u5B8F\u7684\u6587\u4EF6(.{extension})\u3002",
  noticeMacrosDropped: "\u6587\u4EF6\u5DF2\u4FDD\u5B58,\u4F46\u672A\u5305\u542B\u5176\u4E2D\u7684\u5B8F\u3002",
  saveCancelled: "\u5DF2\u53D6\u6D88\u4FDD\u5B58\u3002\u5B8F\u4ECD\u4FDD\u7559\u5728\u6253\u5F00\u7684\u6587\u6863\u4E2D\u3002",
  ...chunkJRDBDVHA_cjs.MACRO_SECURITY_COPY["zh-CN"],
  iconCritical: "\u9519\u8BEF",
  iconQuestion: "\u95EE\u9898",
  iconExclamation: "\u8B66\u544A",
  iconInformation: "\u4FE1\u606F",
  defaultTitle: "Visual Basic"
};

// src/vba/strings/index.ts
var VBA_UI_STRINGS = {
  en: vbaStringsEn,
  fr: vbaStringsFr,
  de: vbaStringsDe,
  es: vbaStringsEs,
  "zh-CN": vbaStringsZhCN,
  ja: vbaStringsJa,
  ko: vbaStringsKo
};
function vbaUiStrings(locale, overrides) {
  const table = VBA_UI_STRINGS[chunkJRDBDVHA_cjs.vbaUiLocale(locale)];
  return overrides ? { ...table, ...overrides } : table;
}
function formatVbaString(template, values) {
  return template.replace(
    /\{(\w+)\}/g,
    (whole, name) => name in values ? String(values[name]) : whole
  );
}
function vbaTranslator(strings) {
  return (key, values) => values ? formatVbaString(strings[key], values) : strings[key];
}
function procedureObjects(procedures) {
  const seen = /* @__PURE__ */ new Set();
  for (const entry of procedures) if (entry.object) seen.add(entry.object);
  const collator = new Intl.Collator(void 0, { sensitivity: "base" });
  return [...seen].sort((a, b) => collator.compare(a, b));
}
function proceduresOf(procedures, object) {
  return procedures.filter((entry) => (entry.object ?? "") === object);
}
function procedureLabel(entry) {
  const prefix = entry.object ? `${entry.object}_` : "";
  const name = prefix && entry.name.toLowerCase().startsWith(prefix.toLowerCase()) ? entry.name.slice(prefix.length) : entry.name;
  return entry.kind ? `${name} (${entry.kind})` : name;
}
function renderCodeBar(input) {
  const { procedures, current, t } = input;
  const object = current?.object ?? "";
  const objects = procedureObjects(procedures);
  const listed = proceduresOf(procedures, object);
  const pickObject = (event) => {
    const value = event.target.value;
    input.reveal(value ? proceduresOf(procedures, value)[0]?.line ?? 1 : 1);
  };
  return lit.html`<div class="bar"
		><select class="object" aria-label=${t("object")} @change=${pickObject}
			><option value="" ?selected=${!object}>${t("general")}</option
			>${objects.map(
    (name) => lit.html`<option value=${name} ?selected=${name === object}>${name}</option>`
  )}</select
		><select
			class="procedure"
			aria-label=${t("procedure")}
			@change=${(event) => input.reveal(Number(event.target.value) || 1)}
			>${object ? lit.nothing : lit.html`<option value="0" ?selected=${!current}>${t("declarations")}</option>`}${listed.map(
    (entry) => lit.html`<option value=${entry.line} ?selected=${entry === current}
						>${procedureLabel(entry)}</option
					>`
  )}</select
		><span class="position">${t("position", input.caret)}</span>${input.readOnly ? lit.html`<span class="read-only">${t("readOnly")}</span>` : lit.nothing}</div
	>`;
}

// src/vba/editor/code-text.ts
function lineStarts(text) {
  const starts = [0];
  let at = text.indexOf("\n");
  while (at !== -1) {
    starts.push(at + 1);
    at = text.indexOf("\n", at + 1);
  }
  return starts;
}
function lineOf(starts, offset) {
  let low = 0;
  let high = starts.length - 1;
  while (low < high) {
    const mid = low + high + 1 >> 1;
    if ((starts[mid] ?? 0) <= offset) low = mid;
    else high = mid - 1;
  }
  return low;
}
function positionOf(starts, offset) {
  const line = lineOf(starts, offset);
  return { line: line + 1, column: offset - (starts[line] ?? 0) + 1 };
}
function offsetOf(starts, text, line, column = 1) {
  const index = Math.min(Math.max(0, Math.trunc(line) - 1), starts.length - 1);
  const start = starts[index] ?? 0;
  const end = index + 1 < starts.length ? (starts[index + 1] ?? text.length) - 1 : text.length;
  return Math.min(start + Math.max(0, Math.trunc(column) - 1), end);
}
function splitLines(text) {
  return text.split("\n").map((line) => line.endsWith("\r") ? line.slice(0, -1) : line);
}
function continues(line) {
  return /[ \t]_[ \t]*$/.test(line);
}
function logicalStart(lines, index, limit = 64) {
  let at = index;
  while (at > 0 && index - at < limit && continues(lines[at - 1] ?? "")) at--;
  return at;
}
function indentOf(line) {
  return /^[ \t]*/.exec(line)?.[0] ?? "";
}
function procedureAt(procedures, line) {
  let found = null;
  for (const procedure of procedures)
    if (procedure.line <= line && (!found || procedure.line >= found.line)) found = procedure;
  return found;
}
function wordEnd(line, column) {
  let end = column;
  while (end < line.length && /[\p{L}\p{N}_]/u.test(line[end] ?? "")) end++;
  return Math.max(end, Math.min(column + 1, line.length));
}
function findAll(text, query, options, limit = 1e4) {
  if (!query) return [];
  const haystack = options.matchCase ? text : text.toLocaleLowerCase();
  const needle = options.matchCase ? query : query.toLocaleLowerCase();
  const folded = haystack.length === text.length && needle.length === query.length;
  const source = folded ? haystack : text;
  const target = folded ? needle : query;
  const word = /[\p{L}\p{N}_]/u;
  const found = [];
  let at = source.indexOf(target);
  while (at !== -1 && found.length < limit) {
    const end = at + target.length;
    const whole = !options.wholeWord || !word.test(text[at - 1] ?? "") && !word.test(text[end] ?? "");
    if (whole) found.push(at);
    at = source.indexOf(target, at + Math.max(1, target.length));
  }
  return found;
}

// src/vba/editor/code-find.ts
var closedFind = {
  open: false,
  replace: false,
  query: "",
  replacement: "",
  matchCase: false,
  wholeWord: false,
  matches: [],
  current: -1,
  note: ""
};
function refind(state, text, caret) {
  const matches = state.open ? findAll(text, state.query, state) : [];
  const current = matches.length ? Math.max(
    0,
    matches.findIndex((at) => at >= caret)
  ) : -1;
  return { ...state, matches, current };
}
function replaceAllEdit(text, state) {
  const matches = findAll(text, state.query, state, Number.POSITIVE_INFINITY);
  const first = matches[0];
  if (first === void 0) return null;
  const end = (matches.at(-1) ?? first) + state.query.length;
  let inserted = "";
  let from = first;
  for (const at of matches) {
    inserted += text.slice(from, at) + state.replacement;
    from = at + state.query.length;
  }
  return { at: first, removed: text.slice(first, end), inserted, count: matches.length };
}
function step(state, caret, back) {
  const { matches } = state;
  if (!matches.length) return { ...state, current: -1 };
  let index;
  if (back) {
    index = -1;
    for (let at = matches.length - 1; at >= 0; at--)
      if ((matches[at] ?? 0) < caret) {
        index = at;
        break;
      }
    if (index < 0) index = matches.length - 1;
  } else {
    index = matches.findIndex((at) => at >= caret);
    if (index < 0) index = 0;
  }
  return { ...state, current: index };
}
function findStatus(state, t) {
  if (state.note) return state.note;
  if (!state.query) return "";
  if (!state.matches.length) return t("noMatches");
  return t("matchCount", { current: state.current + 1, total: state.matches.length });
}
function renderFind(state, t, readOnly, actions) {
  if (!state.open) return lit.nothing;
  const onKey = (event) => {
    if (event.isComposing) return;
    if (event.key === "Enter" || event.key === "F3") {
      event.preventDefault();
      actions.step(event.shiftKey);
    } else if (event.key === "Escape") {
      event.preventDefault();
      event.stopPropagation();
      actions.close();
    }
  };
  const none = !state.matches.length || readOnly;
  return lit.html`<div class="find" role="search" aria-label=${t("find")} @keydown=${onKey}
		><label
			><span>${t("findWhat")}</span
			><input
				class="find-query"
				type="text"
				autocomplete="off"
				spellcheck="false"
				aria-describedby="find-status"
				.value=${live_js.live(state.query)}
				@input=${(event) => actions.change({ query: event.target.value, note: "" })} /></label
		>${state.replace ? lit.html`<label
						><span>${t("replaceWith")}</span
						><input
							class="find-replacement"
							type="text"
							autocomplete="off"
							spellcheck="false"
							.value=${live_js.live(state.replacement)}
							@input=${(event) => actions.change({ replacement: event.target.value })}
					/></label>` : lit.nothing}<label class="check"
			><input
				type="checkbox"
				.checked=${live_js.live(state.matchCase)}
				@change=${(event) => actions.change({ matchCase: event.target.checked, note: "" })}
			/><span>${t("matchCase")}</span></label
		><label class="check"
			><input
				type="checkbox"
				.checked=${live_js.live(state.wholeWord)}
				@change=${(event) => actions.change({ wholeWord: event.target.checked, note: "" })}
			/><span>${t("wholeWord")}</span></label
		><button
			type="button"
			data-action="find-previous"
			?disabled=${!state.matches.length}
			@click=${() => actions.step(true)}
			>${t("findPrevious")}</button
		><button
			type="button"
			data-action="find-next"
			?disabled=${!state.matches.length}
			@click=${() => actions.step(false)}
			>${t("findNext")}</button
		>${state.replace ? lit.html`<button
							type="button"
							data-action="replace"
							?disabled=${none}
							@click=${actions.replaceOne}
							>${t("replace")}</button
						><button
							type="button"
							data-action="replace-all"
							?disabled=${none}
							@click=${actions.replaceAll}
							>${t("replaceAll")}</button
						>` : lit.nothing}<span id="find-status" class="find-status" role="status" aria-live="polite"
			>${findStatus(state, t)}</span
		><button
			type="button"
			class="find-close"
			aria-label=${t("closeFind")}
			title=${t("closeFind")}
			@click=${actions.close}
			>×</button
		></div
	>`;
}

// src/vba/editor/code-find-actions.ts
var CodeFindController = class {
  constructor(host) {
    this.host = host;
  }
  host;
  open(replace) {
    const { area, code } = this.host;
    const picked = area ? code.slice(area.selectionStart, area.selectionEnd) : "";
    const query = picked && !picked.includes("\n") ? picked : this.host.find.query;
    this.host.find = refind(
      { ...this.host.find, open: true, replace, query, note: "" },
      code,
      this.host.anchor
    );
    const field = this.host.renderRoot.querySelector(".find-query");
    field?.select();
    field?.focus();
  }
  step(back) {
    const area = this.host.area;
    const caret = back ? area?.selectionStart ?? 0 : area?.selectionEnd ?? 0;
    if (!this.host.find.open || !this.host.find.query) return this.open(false);
    this.host.find = step(this.host.find, caret, back);
    this.selectMatch();
  }
  selectMatch() {
    const { find } = this.host;
    const at = find.matches[find.current];
    if (at !== void 0) this.host.select(at, at + find.query.length);
  }
  replaceOne() {
    const { find } = this.host;
    const at = find.matches[find.current];
    if (at === void 0) return;
    this.host.replace(at, at + find.query.length, find.replacement);
    this.host.find = step(this.host.find, at + find.replacement.length, false);
    this.selectMatch();
  }
  replaceAll() {
    const edit = this.host.readOnly ? null : replaceAllEdit(this.host.code, this.host.find);
    if (!edit) return;
    this.host.replace(edit.at, edit.at + edit.removed.length, edit.inserted, [edit.at, edit.at]);
    this.host.find = {
      ...this.host.find,
      note: this.host.t("replacedCount", { count: edit.count })
    };
  }
  /** The Find bar's callbacks. */
  get actions() {
    return {
      change: (next) => {
        this.host.find = refind({ ...this.host.find, ...next }, this.host.code, this.host.anchor);
        if (next.query !== void 0) this.selectMatch();
      },
      step: (back) => this.step(back),
      replaceOne: () => this.replaceOne(),
      replaceAll: () => this.replaceAll(),
      close: () => {
        this.host.find = { ...this.host.find, open: false, matches: [], current: -1 };
        this.host.focusCode();
      }
    };
  }
};

// src/vba/editor/code-edits.ts
var TAB_WIDTH = 4;
function indent(text, starts, from, to) {
  const first = lineOf(starts, from);
  const last = lineOf(starts, Math.max(from, to - (to > from ? 1 : 0)));
  const wholeLine = to - from >= lineLength(text, starts, first) && to > from;
  if (first === last && !wholeLine) {
    const column = from - (starts[first] ?? 0);
    const pad = " ".repeat(TAB_WIDTH - column % TAB_WIDTH);
    return { start: from, end: to, insert: pad, select: [from + pad.length, from + pad.length] };
  }
  return shiftLines(text, starts, first, last, 1);
}
function outdent(text, starts, from, to) {
  const first = lineOf(starts, from);
  const last = lineOf(starts, Math.max(from, to - (to > from ? 1 : 0)));
  return shiftLines(text, starts, first, last, -1);
}
function lineLength(text, starts, line) {
  const start = starts[line] ?? 0;
  const end = line + 1 < starts.length ? (starts[line + 1] ?? text.length) - 1 : text.length;
  return end - start;
}
function shiftLines(text, starts, first, last, direction) {
  const start = starts[first] ?? 0;
  const end = last + 1 < starts.length ? (starts[last + 1] ?? text.length) - 1 : text.length;
  const lines = text.slice(start, end).split("\n");
  const shifted = lines.map((line) => {
    if (direction > 0) return line.trim() ? " ".repeat(TAB_WIDTH) + line : line;
    const lead = indentOf(line);
    let drop = 0;
    let width = 0;
    while (drop < lead.length && width < TAB_WIDTH) {
      width += lead[drop] === "	" ? TAB_WIDTH : 1;
      drop++;
    }
    return line.slice(drop);
  });
  const insert = shifted.join("\n");
  return { start, end, insert, select: [start, start + insert.length] };
}
function newline(text, starts, from, to) {
  const line = lineOf(starts, from);
  const lead = indentOf(text.slice(starts[line] ?? 0, from));
  const insert = `
${lead}`;
  return { start: from, end: to, insert, select: [from + insert.length, from + insert.length] };
}

// src/vba/editor/code-keys.ts
var CodeKeys = class {
  constructor(host) {
    this.host = host;
  }
  host;
  /** Escape was pressed: the next Tab leaves the code instead of indenting. */
  leaving = false;
  apply(make, area) {
    const edit = make(
      this.host.code,
      this.host.offsets,
      area.selectionStart,
      area.selectionEnd
    );
    this.host.replace(edit.start, edit.end, edit.insert, edit.select);
  }
  keydown(event) {
    const area = this.host.area;
    if (!area || event.isComposing) return;
    this.host.noteSelection();
    const leaving = this.leaving;
    this.leaving = false;
    const mod = event.ctrlKey || event.metaKey;
    const key = event.key.length === 1 ? event.key.toLowerCase() : event.key;
    if (key === "Escape") {
      event.preventDefault();
      event.stopPropagation();
      this.leaving = true;
    } else if (key === "Tab" && !mod && !event.altKey) {
      if (leaving || this.host.readOnly) return;
      event.preventDefault();
      this.apply(event.shiftKey ? outdent : indent, area);
    } else if (key === "Enter" && !mod && !event.altKey && !event.shiftKey) {
      if (this.host.readOnly) return;
      event.preventDefault();
      this.apply(newline, area);
    } else if (mod && !event.altKey && (key === "z" || key === "y")) {
      event.preventDefault();
      if (key === "y" || event.shiftKey) this.host.redo();
      else this.host.undo();
    } else if (mod && !event.altKey && (key === "f" || key === "h")) {
      event.preventDefault();
      this.host.openFind(key === "h" && !this.host.readOnly);
    } else if (key === "F3") {
      event.preventDefault();
      this.host.findStep(event.shiftKey);
    }
  }
  /** Undo and redo from the browser's own menu or gestures go through the pane's history. */
  beforeInput(event) {
    if (event.inputType === "historyUndo" || event.inputType === "historyRedo") {
      event.preventDefault();
      if (event.inputType === "historyUndo") this.host.undo();
      else this.host.redo();
      return;
    }
    this.host.noteSelection();
  }
};

// src/vba/editor/code-segments.ts
var LONG_LINE = 2e3;
var MAX_LINE_TOKENS = 2e3;
var MAX_LINE_MARKS = 500;
var CACHE_LIMIT = 4e3;
var WindowHighlighter = class {
  cache = /* @__PURE__ */ new Map();
  /** Milliseconds the last highlighter call took (0 when the window came from the cache). */
  lastMs = 0;
  /** How many lines the last highlighter call covered. */
  lastLines = 0;
  /** Forget every cached line (a new highlighter or a new module). */
  reset() {
    this.cache.clear();
  }
  /** Tokens of lines `from` to `to` (exclusive), highlighting the window when any line changed. */
  tokens(lines, from, to, highlight) {
    this.lastMs = 0;
    if (!highlight) return lines.slice(from, to).map(() => []);
    const fresh = (index) => {
      const entry = this.cache.get(index);
      return !!entry && entry.text === lines[index] && entry.continued === continues(lines[index - 1] ?? "");
    };
    let stale = false;
    for (let index = from; index < to && !stale; index++) stale = !fresh(index);
    if (stale) this.fill(lines, from, to, highlight);
    return lines.slice(from, to).map((_, offset) => this.cache.get(from + offset)?.tokens ?? []);
  }
  fill(lines, from, to, highlight) {
    if (this.cache.size > CACHE_LIMIT) this.cache.clear();
    const start = logicalStart(lines, from);
    const window = lines.slice(start, to).map((line2) => line2.length > LONG_LINE ? "" : line2);
    const offsets = [];
    let total = 0;
    for (const line2 of window) {
      offsets.push(total);
      total += line2.length + 1;
    }
    const began = performance.now();
    let found = [];
    try {
      found = highlight(window.join("\n"));
    } catch {
      found = [];
    }
    this.lastMs = performance.now() - began;
    this.lastLines = window.length;
    const perLine = window.map(() => []);
    let line = 0;
    const sorted = Array.isArray(found) ? [...found].sort((a, b) => a.start - b.start) : [];
    for (const token of sorted) {
      if (!(token.end > token.start)) continue;
      while (line + 1 < offsets.length && (offsets[line + 1] ?? 0) <= token.start) line++;
      for (let at = line; at < window.length; at++) {
        const base = offsets[at] ?? 0;
        const length = window[at]?.length ?? 0;
        if (token.start >= base + length + 1) continue;
        if (token.end <= base) break;
        const start2 = Math.max(0, token.start - base);
        const end = Math.min(length, token.end - base);
        const list = perLine[at];
        if (end > start2 && list && list.length < MAX_LINE_TOKENS)
          list.push({ kind: token.kind, start: start2, end });
      }
    }
    lines.slice(start, to).forEach((text, offset) => {
      const index = start + offset;
      this.cache.set(index, {
        text,
        continued: continues(lines[index - 1] ?? ""),
        tokens: perLine[offset] ?? []
      });
    });
  }
};
var clip = (value, low, high) => Math.min(Math.max(value, low), high);
function lineSegments(text, tokens, marks, from = 0, to = text.length) {
  const low = clip(from, 0, text.length);
  const high = clip(to, low, text.length);
  if (high <= low) return [];
  const ordered = [...tokens].sort((a, b) => a.start - b.start);
  const kept = [];
  let reached = low;
  for (const token2 of ordered) {
    if (kept.length >= MAX_LINE_TOKENS) break;
    const start = Math.max(token2.start, reached);
    const end = Math.min(token2.end, high);
    if (end <= start) continue;
    kept.push({ kind: token2.kind, start, end });
    reached = end;
  }
  const edges = [];
  for (const mark of marks) {
    if (edges.length >= 2 * MAX_LINE_MARKS) break;
    const start = clip(mark.start, low, high);
    const end = clip(mark.end, low, high);
    if (end <= start) continue;
    edges.push({ at: start, className: mark.className, delta: 1 });
    edges.push({ at: end, className: mark.className, delta: -1 });
  }
  edges.sort((a, b) => a.at - b.at || a.delta - b.delta);
  const points = /* @__PURE__ */ new Set([low, high]);
  for (const token2 of kept) points.add(token2.start).add(token2.end);
  for (const edge2 of edges) points.add(edge2.at);
  const sortedPoints = [...points].sort((a, b) => a - b);
  const active = [];
  const segments = [];
  let token = 0;
  let edge = 0;
  for (let index = 0; index + 1 < sortedPoints.length; index++) {
    const start = sortedPoints[index];
    const end = sortedPoints[index + 1];
    while (edge < edges.length && edges[edge].at <= start) {
      const { className: className2, delta } = edges[edge++];
      if (delta > 0) active.push(className2);
      else active.splice(active.indexOf(className2), 1);
    }
    while (token < kept.length && kept[token].end <= start) token++;
    const current = kept[token];
    const kind = current && current.start <= start ? `t-${current.kind}` : "";
    const className = [kind, ...active].filter(Boolean).join(" ");
    const previous = segments.at(-1);
    if (previous && previous.className === className) previous.text += text.slice(start, end);
    else segments.push({ text: text.slice(start, end), className });
  }
  return segments;
}

// src/vba/editor/code-lines.ts
var LINE_HEIGHT = 19;
var OVERSCAN = 40;
var FALLBACK_ROWS = 40;
function visibleWindow(scrollTop, height, count) {
  const first = Math.floor(Math.max(0, scrollTop) / LINE_HEIGHT);
  const rows = height > 0 ? Math.ceil(height / LINE_HEIGHT) + 1 : FALLBACK_ROWS;
  return {
    from: Math.max(0, first - OVERSCAN),
    to: Math.min(count, first + rows + OVERSCAN)
  };
}
var SQUIGGLE = {
  error: "sq-error",
  warning: "sq-warning",
  info: "sq-info"
};
function diagnosticMarks(lines, diagnostics, window) {
  const marks = /* @__PURE__ */ new Map();
  for (const item of diagnostics) {
    const index = Math.trunc(item.line) - 1;
    if (index < window.from || index >= window.to) continue;
    const text = lines[index] ?? "";
    const start = Math.min(Math.max(0, Math.trunc(item.column) - 1), Math.max(0, text.length - 1));
    const end = item.length ? Math.min(text.length, start + item.length) : wordEnd(text, start);
    const list = marks.get(index) ?? [];
    list.push({
      start,
      end: Math.max(end, start + 1),
      className: SQUIGGLE[item.severity] ?? "sq-error"
    });
    marks.set(index, list);
  }
  return marks;
}
function findMarks(starts, find, window, marks) {
  if (!find.open || !find.query) return;
  const low = starts[window.from] ?? 0;
  const high = starts[window.to] ?? Number.POSITIVE_INFINITY;
  let left = 0;
  let right = find.matches.length;
  while (left < right) {
    const mid = left + right >> 1;
    if ((find.matches[mid] ?? 0) < low) left = mid + 1;
    else right = mid;
  }
  for (let index = left; index < find.matches.length; index++) {
    const at = find.matches[index];
    if (at >= high) break;
    const line = lineOf(starts, at);
    const start = at - (starts[line] ?? 0);
    const list = marks.get(line) ?? [];
    const current = index === find.current ? " find-current" : "";
    list.push({ start, end: start + find.query.length, className: `find-match${current}` });
    marks.set(line, list);
  }
}
function visibleColumns(scrollLeft, width, charWidth) {
  const size = charWidth > 0 ? charWidth : 8;
  const first = Math.floor(Math.max(0, scrollLeft) / size);
  const count = Math.ceil((width > 0 ? width : 1200) / size);
  return { from: Math.max(0, first - 200), to: first + count + 200, width: size };
}
var TAB_SIZE = 4;
function lineSlice(text, columns) {
  let column = 0;
  let from = 0;
  for (; from < text.length; from++) {
    if (column >= columns.from && column % TAB_SIZE === 0) break;
    const code = text.charCodeAt(from);
    if (code === 9) column += TAB_SIZE - column % TAB_SIZE;
    else if (code >= 32 && code <= 126) column++;
    else return null;
  }
  const start = column;
  let to = from;
  for (; to < text.length && column < columns.to; to++)
    column += text.charCodeAt(to) === 9 ? TAB_SIZE - column % TAB_SIZE : 1;
  return { from, to, column: start };
}
function hasLongLine(lines, window) {
  for (let index = window.from; index < window.to; index++)
    if ((lines[index]?.length ?? 0) > LONG_LINE) return true;
  return false;
}
function renderLines(input) {
  const { lines, window, columns } = input;
  const tokens = input.tokens.tokens(lines, window.from, window.to, input.highlighter);
  const marks = diagnosticMarks(lines, input.diagnostics, window);
  findMarks(input.starts, input.find, window, marks);
  const numbers = [];
  const drawn = [];
  for (let index = window.from; index < window.to; index++) {
    const top = `top: ${index * LINE_HEIGHT}px`;
    const text = lines[index] ?? "";
    const slice = text.length > LONG_LINE ? lineSlice(text, columns) : null;
    const { from, to, column } = slice ?? { from: 0, to: text.length, column: 0 };
    const segments = lineSegments(
      text,
      tokens[index - window.from] ?? [],
      marks.get(index) ?? [],
      from,
      to
    );
    const style = column ? `${top}; margin-left: ${column * columns.width}px` : top;
    const line = index + 1;
    const active = input.debugLines?.current === line;
    const point = input.debugLines?.points.has(line);
    const toggle2 = input.debugLines?.toggle;
    numbers.push(
      lit.html`<div
				class="number"
				style=${top}
				data-line=${line}
				?data-breakpoint=${point}
				?data-condition=${input.debugLines?.conditions?.has(line)}
				?data-next=${active}
				?data-toggle=${!!toggle2}
				@click=${toggle2 ? () => toggle2(line) : void 0}
				>${line}</div
			>`
    );
    drawn.push(
      lit.html`<div class="line" style=${style} ?data-next=${active} ?data-breakpoint=${point}
				>${segments.map(
        (segment) => segment.className ? lit.html`<span class=${segment.className}>${segment.text}</span>` : segment.text
      )}</div
			>`
    );
  }
  return { numbers, lines: drawn };
}

// src/vba/editor/code-measure.ts
var RUN = 64;
var CodeMeasure = class {
  constructor(host) {
    this.host = host;
    host.addController(this);
  }
  host;
  /** Pixel width of one column, or 0 before the pane has been laid out. */
  charWidth = 0;
  observer;
  observed = null;
  connected = false;
  /** The columns to draw of a long line for the textarea's scroll position and width. */
  columns(area) {
    return visibleColumns(area?.scrollLeft ?? 0, area?.clientWidth ?? 0, this.charWidth);
  }
  hostConnected() {
    this.connected = true;
    const fonts = this.host.ownerDocument.fonts;
    void fonts?.ready.then(() => {
      if (this.connected) this.refresh();
    });
  }
  hostDisconnected() {
    this.connected = false;
    this.observer?.disconnect();
    this.observer = void 0;
    this.observed = null;
  }
  hostUpdated() {
    this.observe();
    if (!this.charWidth && this.measure()) this.host.requestUpdate();
  }
  /** Measure again and redraw (a resize can change the lines that fit even at the same width). */
  refresh() {
    this.measure();
    this.host.requestUpdate();
  }
  /** Measure the column width; true when it changed. */
  measure() {
    const run = this.host.renderRoot.querySelector(".measure");
    const width = (run?.getBoundingClientRect().width ?? 0) / RUN;
    if (!(width > 0) || width === this.charWidth) return false;
    this.charWidth = width;
    return true;
  }
  observe() {
    const view = this.host.renderRoot.querySelector(".view");
    if (!view || view === this.observed) return;
    this.observer ??= this.makeObserver();
    if (this.observed) this.observer?.unobserve(this.observed);
    this.observed = view;
    this.observer?.observe(view);
  }
  makeObserver() {
    const Observer = this.host.ownerDocument.defaultView?.ResizeObserver;
    return Observer ? new Observer(() => {
      if (this.connected) this.refresh();
    }) : void 0;
  }
};

// raw-css:src/vba/editor/code-pane.css?raw
var code_pane_default = "/* The code window: a toolbar row, an optional find row, and the gutter beside a textarea that\n   sits over the drawn lines. The textarea's text is transparent: what shows is the overlay, line\n   for line on the same metrics. Hosts may set --office-vba-* colours. */\n:host {\n	--_line: 19px;\n	--_pad: 4px;\n	--_mono: ui-monospace, 'Cascadia Mono', Consolas, 'Courier New', monospace;\n	--_keyword: var(--office-vba-keyword, light-dark(#00007f, #6cb0f5));\n	--_type: var(--office-vba-type, light-dark(#00607f, #4ec9b0));\n	--_comment: var(--office-vba-comment, light-dark(#007a00, #74b45f));\n	--_string: var(--office-vba-string, light-dark(#a31515, #e3a27f));\n	--_number: var(--office-vba-number, light-dark(#09644c, #b5cea8));\n	--_directive: var(--office-vba-directive, light-dark(#7a1fa2, #d19ae0));\n	--_header: var(--office-vba-header, var(--office-muted-foreground));\n	--_invalid: var(--office-vba-invalid, var(--office-danger));\n	display: flex;\n	flex-direction: column;\n	min-height: 0;\n	min-width: 0;\n	background: var(--office-background);\n	color: var(--office-foreground);\n	font: var(--office-font-size) / 1.3 var(--office-font);\n}\n:host([hidden]) {\n	display: none !important;\n}\n.bar,\n.find {\n	display: flex;\n	flex-wrap: wrap;\n	align-items: center;\n	gap: var(--office-space-2);\n	padding: var(--office-space-1) var(--office-space-2);\n	border-bottom: var(--office-border-width) solid var(--office-border);\n	background: var(--office-surface);\n}\n.object,\n.procedure {\n	min-width: 10rem;\n	max-width: 100%;\n	min-height: var(--office-control-height);\n	border: var(--office-border-width) solid var(--office-control-border);\n	border-radius: var(--office-radius);\n	background: var(--office-background);\n	color: var(--office-foreground);\n	font: inherit;\n}\n.position {\n	margin-inline-start: auto;\n	color: var(--office-foreground);\n	font-variant-numeric: tabular-nums;\n}\n.read-only {\n	padding: 0 var(--office-space-2);\n	border-radius: var(--office-radius);\n	background: var(--office-notice-background);\n	color: var(--office-notice-foreground);\n}\n.find label {\n	display: inline-flex;\n	align-items: center;\n	gap: var(--office-space-2);\n}\n.find label.check {\n	gap: var(--office-space-1);\n}\n.find input[type='text'] {\n	width: 12rem;\n	min-height: var(--office-control-height);\n	padding: 0 var(--office-space-1-5);\n	border: var(--office-border-width) solid var(--office-control-border);\n	border-radius: var(--office-radius);\n	background: var(--office-background);\n	color: var(--office-foreground);\n	font: inherit;\n}\n.find button {\n	min-height: var(--office-control-height);\n	padding: 0 var(--office-space-2);\n	border: var(--office-border-width) solid var(--office-border);\n	border-radius: var(--office-radius);\n	background: var(--office-background);\n	color: var(--office-foreground);\n	font: inherit;\n	cursor: pointer;\n}\n.find button:hover:not(:disabled) {\n	background: var(--office-selected);\n}\n.find button:disabled {\n	color: var(--office-muted-foreground);\n	cursor: default;\n}\n.find-status {\n	color: var(--office-foreground);\n}\n.find-close {\n	margin-inline-start: auto;\n	min-width: var(--office-control-height);\n}\n.procedure:focus-visible,\n.find input:focus-visible,\n.find button:focus-visible {\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: var(--office-focus-offset);\n}\n.view {\n	position: relative;\n	display: flex;\n	flex: 1 1 auto;\n	min-height: 0;\n	font: 13px / var(--_line) var(--_mono);\n	font-variant-ligatures: none;\n	tab-size: 4;\n}\n.gutter {\n	position: relative;\n	flex: none;\n	width: 4.5em;\n	overflow: hidden;\n	border-inline-end: var(--office-border-width) solid var(--office-border);\n	background: var(--office-background);\n	color: var(--office-muted-foreground);\n	text-align: end;\n	user-select: none;\n}\n.gutter-layer,\n.layer {\n	position: absolute;\n	inset: 0;\n	padding-top: var(--_pad);\n	will-change: transform;\n}\n.number,\n.line {\n	position: absolute;\n	height: var(--_line);\n	white-space: pre;\n}\n.number {\n	inset-inline: 0;\n	margin-top: var(--_pad);\n	padding-inline-end: var(--office-space-2);\n}\n.line {\n	left: 0;\n	margin-top: var(--_pad);\n	padding-left: var(--office-space-2);\n}\n.number[data-toggle] {\n	cursor: pointer;\n}\n.number[data-toggle]:hover {\n	background: var(--office-selected);\n}\n.number[data-breakpoint]::before,\n.number[data-next]::after {\n	content: '';\n	position: absolute;\n	inset-inline-start: var(--office-space-1);\n	top: 50%;\n	transform: translateY(-50%);\n	width: 10px;\n	height: 10px;\n	border-radius: 50%;\n	background: var(--office-danger);\n}\n/* A ring: this breakpoint does not always pause. */\n.number[data-condition]::before {\n	box-sizing: border-box;\n	border: 3px solid var(--office-danger);\n	background: transparent;\n}\n.number[data-next]::after {\n	width: 14px;\n	height: 14px;\n	border-radius: 0;\n	background: var(--office-accent-ink);\n	clip-path: polygon(0 34%, 50% 34%, 50% 0, 100% 50%, 50% 100%, 50% 66%, 0 66%);\n}\n.number[data-next][data-breakpoint]::before {\n	inset-inline-start: calc(var(--office-space-1) + 15px);\n}\n.line[data-breakpoint] {\n	background: color-mix(in srgb, var(--office-danger) 12%, transparent);\n}\n.line[data-next] {\n	min-width: 100%;\n	background: color-mix(in srgb, var(--office-warning) 23%, transparent);\n	box-shadow: inset 3px 0 var(--office-warning);\n}\n@media (forced-colors: active) {\n	.number[data-next]::after,\n	.number[data-breakpoint]::before {\n		forced-color-adjust: none;\n		background: CanvasText;\n	}\n	.number[data-condition]::before {\n		border-color: CanvasText;\n		background: transparent;\n	}\n	.line[data-next] {\n		outline: 1px solid Highlight;\n	}\n}\n.code {\n	position: relative;\n	flex: 1 1 auto;\n	min-width: 0;\n}\n.overlay {\n	position: absolute;\n	inset: 0;\n	overflow: hidden;\n	pointer-events: none;\n}\n.layer {\n	padding-top: 0;\n}\ntextarea {\n	position: absolute;\n	inset: 0;\n	box-sizing: border-box;\n	width: 100%;\n	height: 100%;\n	margin: 0;\n	padding: var(--_pad) var(--office-space-2);\n	border: 0;\n	outline: none;\n	resize: none;\n	overflow: auto;\n	background: transparent;\n	color: transparent;\n	caret-color: var(--office-foreground);\n	font: inherit;\n	font-variant-ligatures: none;\n	white-space: pre;\n	tab-size: 4;\n}\n.code:focus-within {\n	box-shadow: inset 0 0 0 var(--office-focus-width) var(--office-ring);\n}\ntextarea::selection {\n	background: color-mix(in srgb, var(--office-accent) 30%, transparent);\n	color: transparent;\n}\n.t-keyword {\n	color: var(--_keyword);\n}\n.t-type {\n	color: var(--_type);\n}\n.t-comment {\n	color: var(--_comment);\n}\n.t-string,\n.t-date {\n	color: var(--_string);\n}\n.t-number {\n	color: var(--_number);\n}\n.t-directive {\n	color: var(--_directive);\n}\n.t-header {\n	color: var(--_header);\n}\n.t-invalid {\n	color: var(--_invalid);\n}\n.sq-error,\n.sq-warning,\n.sq-info {\n	text-decoration: underline wavy;\n	text-decoration-skip-ink: none;\n	text-underline-offset: 3px;\n}\n.sq-error {\n	text-decoration-color: var(--office-danger);\n}\n.sq-warning {\n	text-decoration-color: var(--office-warning);\n}\n.sq-info {\n	text-decoration-color: var(--office-accent);\n}\n.find-match {\n	background: color-mix(in srgb, var(--office-warning) 30%, transparent);\n	border-radius: 2px;\n}\n.find-match.find-current {\n	outline: 1px solid var(--office-warning);\n}\n.sr-only {\n	position: absolute;\n	width: 1px;\n	height: 1px;\n	margin: 0;\n	overflow: hidden;\n	clip-path: inset(50%);\n	white-space: nowrap;\n}\n/* One run of 64 digits in the code font: its width gives the column width long lines use. */\n.measure {\n	position: absolute;\n	visibility: hidden;\n	white-space: pre;\n	font: inherit;\n}\n@media (pointer: coarse) {\n	.object,\n	.procedure,\n	.find input[type='text'],\n	.find button {\n		min-height: var(--office-target-size-touch);\n	}\n}\n@media (forced-colors: active) {\n	/* System colours replace the highlighting: show the textarea's own text, hide the overlay. */\n	.overlay {\n		display: none;\n	}\n	textarea {\n		color: CanvasText;\n		caret-color: CanvasText;\n	}\n	.code:focus-within {\n		box-shadow: none;\n		outline: 2px solid Highlight;\n	}\n	.gutter,\n	.bar,\n	.find {\n		border-color: CanvasText;\n	}\n	.find button:disabled {\n		color: GrayText;\n	}\n}\n";

// src/vba/editor/code-buffer.ts
var PROBE = 64;
var CodeBuffer = class {
  text = "";
  lines = [""];
  starts = [0];
  crlf = false;
  source = "";
  /** Replace everything; true when the text changed. */
  load(source) {
    if (source === this.source) return false;
    const raw = String(source ?? "");
    const text = raw.replace(/\r\n?/g, "\n");
    this.crlf = raw.includes("\r\n");
    this.source = raw;
    if (text === this.text) return false;
    this.text = text;
    this.lines = splitLines(text);
    this.starts = lineStarts(text);
    return true;
  }
  /** The text with the line ends it was loaded with (built once per change, when asked). */
  get value() {
    this.source ??= this.crlf ? this.text.replace(/\n/g, "\r\n") : this.text;
    return this.source;
  }
  /**
   * Apply an edit that turned the text into `next` (`next` is optional: the buffer builds it):
   * only the lines from the edit's first to its last are re-split, and later line starts shift.
   */
  apply(edit, next) {
    const { at, removed, inserted } = edit;
    const first = lineOf(this.starts, at);
    const last = lineOf(this.starts, at + removed.length);
    const lineStart = this.starts[first] ?? 0;
    const nextLineStart = this.starts[last + 1];
    this.text = next ?? this.text.slice(0, at) + inserted + this.text.slice(at + removed.length);
    const delta = inserted.length - removed.length;
    const end = nextLineStart === void 0 ? this.text.length : nextLineStart + delta - 1;
    const changed = this.text.slice(lineStart, end).split("\n");
    if (changed.length === last - first + 1) {
      let offset = lineStart;
      for (let index = 0; index < changed.length; index++) {
        const line = changed[index];
        this.lines[first + index] = line;
        this.starts[first + index] = offset;
        offset += line.length + 1;
      }
      if (delta)
        for (let index = last + 1; index < this.starts.length; index++)
          this.starts[index] = this.starts[index] + delta;
    } else {
      const starts = [];
      let offset = lineStart;
      for (const line of changed) {
        starts.push(offset);
        offset += line.length + 1;
      }
      this.lines = this.lines.slice(0, first).concat(changed, this.lines.slice(last + 1));
      const tail = this.starts.slice(last + 1);
      for (let index = 0; index < tail.length; index++) tail[index] = tail[index] + delta;
      this.starts = this.starts.slice(0, first).concat(starts, tail);
    }
    this.source = null;
  }
};
function inputEdit(previous, next, before, after) {
  const delta = next.length - previous.length;
  let start = Math.max(0, Math.min(before[0], after[0], previous.length, next.length));
  let tailNext = Math.min(next.length, Math.max(before[1] + delta, after[1], start));
  let tailPrevious = tailNext - delta;
  const consistent = tailPrevious >= start && tailPrevious <= previous.length && previous.slice(Math.max(0, start - PROBE), start) === next.slice(Math.max(0, start - PROBE), start) && previous.slice(tailPrevious, tailPrevious + PROBE) === next.slice(tailNext, tailNext + PROBE);
  if (!consistent) {
    start = 0;
    tailNext = next.length;
    tailPrevious = previous.length;
  }
  while (start < tailPrevious && start < tailNext && previous.charCodeAt(start) === next.charCodeAt(start))
    start++;
  while (tailPrevious > start && tailNext > start && previous.charCodeAt(tailPrevious - 1) === next.charCodeAt(tailNext - 1)) {
    tailPrevious--;
    tailNext--;
  }
  if (start === tailPrevious && start === tailNext) return null;
  return {
    at: start,
    removed: previous.slice(start, tailPrevious),
    inserted: next.slice(start, tailNext),
    before,
    after
  };
}

// src/vba/editor/code-history.ts
var MERGE_WINDOW = 1e3;
var CodeHistory = class {
  constructor(depth = 100, now = () => Date.now()) {
    this.depth = depth;
    this.now = now;
  }
  depth;
  now;
  done = [];
  undone = [];
  lastTime = 0;
  sealed = true;
  get canUndo() {
    return this.done.length > 0;
  }
  get canRedo() {
    return this.undone.length > 0;
  }
  /** Record an edit; `typing` lets it merge with the typing run before it. */
  push(edit, typing = false) {
    this.undone.length = 0;
    const time = this.now();
    const last = this.done.at(-1);
    if (typing && !this.sealed && last && time - this.lastTime < MERGE_WINDOW && mergeable(last, edit))
      this.done[this.done.length - 1] = {
        at: last.at,
        removed: last.removed,
        inserted: last.inserted + edit.inserted,
        before: last.before,
        after: edit.after
      };
    else {
      this.done.push(edit);
      if (this.done.length > this.depth) this.done.shift();
    }
    this.lastTime = time;
    this.sealed = !typing || /\n/.test(edit.inserted);
  }
  /** End the current typing run (the caret moved, the pane lost focus). */
  seal() {
    this.sealed = true;
  }
  /** The edit to reverse, moved to the redo stack. */
  undo() {
    const edit = this.done.pop() ?? null;
    if (edit) this.undone.push(edit);
    this.sealed = true;
    return edit;
  }
  /** The edit to reapply, moved back to the undo stack. */
  redo() {
    const edit = this.undone.pop() ?? null;
    if (edit) this.done.push(edit);
    this.sealed = true;
    return edit;
  }
  clear() {
    this.done.length = 0;
    this.undone.length = 0;
    this.sealed = true;
  }
};
function mergeable(last, edit) {
  return !last.removed && !edit.removed && edit.at === last.at + last.inserted.length && !/\n/.test(last.inserted);
}

// src/vba/editor/code-session.ts
var VBA_CODE_CHANGE_EVENT = "office-vba-code-change";
function oneCharacter(text) {
  return text.length === 1 || text.length === 2 && (text.codePointAt(0) ?? 0) > 65535;
}
var CodeSession = class {
  constructor(host) {
    this.host = host;
  }
  host;
  buffer = new CodeBuffer();
  history = new CodeHistory();
  tokens = /* @__PURE__ */ new WeakMap();
  composing = null;
  /** A new text: no history and no composition in progress. */
  reset() {
    this.history.clear();
    this.composing = null;
  }
  /** Replace `start`..`end` with `insert` as one undo step and select `select` after it. */
  replace(start, end, insert, select) {
    const area = this.host.area;
    if (!area || this.host.readOnly) return;
    const removed = this.buffer.text.slice(start, end);
    if (!removed && !insert) return;
    const edit = {
      at: start,
      removed,
      inserted: insert,
      before: [area.selectionStart, area.selectionEnd],
      after: select ?? [start + insert.length, start + insert.length]
    };
    this.write(edit);
    this.history.push(edit, false);
    this.changed(edit);
  }
  changed(edit, undo = false) {
    if (!edit.removed && !this.composing) return this.host.changed();
    const token = this.composing?.token ?? this.tokens.get(edit) ?? {};
    this.tokens.set(edit, token);
    this.host.changed({ token, undo });
  }
  undo() {
    if (!this.host.area || this.host.readOnly) return;
    this.travel(this.history.undo(), true);
  }
  redo() {
    if (!this.host.area || this.host.readOnly) return;
    this.travel(this.history.redo(), false);
  }
  travel(edit, back) {
    if (!edit || !this.host.area || this.host.readOnly) return;
    this.write({
      at: edit.at,
      removed: back ? edit.inserted : edit.removed,
      inserted: back ? edit.removed : edit.inserted,
      before: edit.after,
      after: back ? edit.before : edit.after
    });
    this.changed(edit, back);
  }
  /** Apply an edit to the textarea (only the changed range) and to the buffer. */
  write(edit) {
    const area = this.host.area;
    if (!area) return;
    const top = area.scrollTop;
    area.setRangeText(edit.inserted, edit.at, edit.at + edit.removed.length);
    area.scrollTop = top;
    area.setSelectionRange(edit.after[0], edit.after[1]);
    this.buffer.apply(edit);
    if (this.composing) this.composing = { text: this.buffer.text, before: edit.after, token: {} };
  }
  /**
   * The textarea's own input (typing, paste, cut, drop) from the selection `before`: one undo
   * step, found near the caret. While a composition runs its stages only update the buffer; the
   * composition becomes one step when it ends. False when nothing changed.
   */
  input(event, before) {
    const edit = this.take(before);
    if (!edit) return false;
    if (!this.composing)
      this.history.push(edit, event.inputType === "insertText" && oneCharacter(edit.inserted));
    this.changed(edit);
    return true;
  }
  /**
   * A composition starts or ends. Its stages (k, ka, kan, then the committed text) are one undo
   * step from the selection it started at, so undo never leaves a stage that was not committed.
   */
  compose(event, before) {
    const area = this.host.area;
    if (!area) return;
    if (event.type === "compositionstart") {
      this.history.seal();
      this.composing = {
        text: this.buffer.text,
        before: [area.selectionStart, area.selectionEnd],
        token: {}
      };
      return;
    }
    const start = this.composing;
    this.composing = null;
    if (!start) return;
    if (this.take(before)) this.host.changed({ token: start.token, undo: false });
    const after = [area.selectionStart, area.selectionEnd];
    const edit = inputEdit(start.text, this.buffer.text, start.before, after);
    if (edit) {
      this.tokens.set(edit, start.token);
      this.history.push(edit, false);
    }
  }
  /** Bring the buffer up to the textarea's text; the edit, or null when nothing changed. */
  take(before) {
    const area = this.host.area;
    if (!area) return null;
    const next = area.value;
    const after = [area.selectionStart, area.selectionEnd];
    const edit = inputEdit(this.buffer.text, next, before, after);
    if (edit) this.buffer.apply(edit, next);
    return edit;
  }
};
function renderCodeView(input) {
  const { on: on2 } = input;
  const scroll = `translate(${-input.scrollLeft}px, ${-input.scrollTop}px)`;
  return lit.html`<div class="view"
		><div class="gutter" aria-hidden="true"
			><div class="gutter-layer" style="transform: translateY(${-input.scrollTop}px)"
				>${input.numbers}</div
			></div
		><div class="code"
			><div class="overlay" aria-hidden="true"
				><span class="measure">${"0".repeat(64)}</span
				><div class="layer" style="transform: ${scroll}">${input.lines}</div></div
			><textarea
				wrap="off"
				spellcheck="false"
				autocapitalize="off"
				autocomplete="off"
				aria-label=${input.label}
				aria-describedby="hint"
				?readonly=${input.readOnly}
				@input=${on2.input}
				@beforeinput=${on2.beforeInput}
				@compositionstart=${on2.compose}
				@compositionend=${on2.compose}
				@keydown=${on2.keydown}
				@scroll=${on2.scroll}
				@keyup=${on2.moved}
				@pointerup=${() => {
    on2.seal();
    on2.moved();
  }}
				@blur=${on2.seal}
			></textarea></div
	></div>`;
}

// src/vba/editor/code-pane.ts
var OfficeUiVbaCodePane = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static styles = chunkYKQC6SDC_cjs.controlStyles(code_pane_default);
  static properties = {
    readOnly: { attribute: "read-only", ...chunkYKQC6SDC_cjs.flag },
    label: { type: String },
    highlighter: { attribute: false },
    diagnostics: { attribute: false },
    debugLines: { attribute: false },
    procedures: { attribute: false },
    locale: { type: String },
    strings: { attribute: false },
    find: { state: true }
  };
  session = new CodeSession(this);
  tokens = new WindowHighlighter();
  keys = new CodeKeys(this);
  finder = new CodeFindController(this);
  window = { from: 0, to: 0 };
  columns = { from: 0, to: 0, width: 8 };
  measure = new CodeMeasure(this);
  selection = [0, 0];
  last = { inputMs: 0, highlightMs: 0, highlightLines: 0 };
  constructor() {
    super();
    this.readOnly = false;
    this.label = "";
    this.highlighter = null;
    this.diagnostics = [];
    this.debugLines = null;
    this.procedures = [];
    this.locale = "";
    this.strings = null;
    this.find = closedFind;
  }
  /** The module's source, with the line endings it was given. */
  get value() {
    return this.buffer.value;
  }
  set value(source) {
    if (!this.buffer.load(source)) return;
    this.session.reset();
    this.selection = [0, 0];
    const area = this.area;
    if (area) {
      area.value = this.buffer.text;
      area.setSelectionRange(0, 0);
      area.scrollTop = 0;
      area.scrollLeft = 0;
    }
    if (this.find.open) this.find = refind(this.find, this.buffer.text, 0);
    this.requestUpdate();
  }
  get metrics() {
    return { ...this.last };
  }
  get canUndo() {
    return this.session.history.canUndo;
  }
  get canRedo() {
    return this.session.history.canRedo;
  }
  get buffer() {
    return this.session.buffer;
  }
  /** 1-based caret line and column. */
  get caret() {
    return positionOf(this.buffer.starts, this.area?.selectionStart ?? this.selection[0]);
  }
  /** The procedure the caret is in, or null in the declarations. */
  get currentProcedure() {
    return procedureAt(this.procedures, this.caret.line);
  }
  get t() {
    return vbaTranslator(vbaUiStrings(this.locale, this.strings));
  }
  get area() {
    return this.renderRoot.querySelector("textarea");
  }
  /** The text as the textarea holds it (`\n` line ends). */
  get code() {
    return this.buffer.text;
  }
  /** Where each line of `code` starts. */
  get offsets() {
    return this.buffer.starts;
  }
  focusCode() {
    this.area?.focus();
  }
  /** Put the caret at a 1-based line and column, scroll it into view and focus the code. */
  reveal(line, column = 1, length = 0) {
    const area = this.area;
    if (!area) return;
    const at = offsetOf(this.buffer.starts, this.buffer.text, line, column);
    const end = Math.min(at + Math.max(0, length), this.buffer.text.length);
    area.focus();
    area.setSelectionRange(at, end);
    this.selection = [at, end];
    this.scrollToLine(Math.max(0, Math.trunc(line) - 1));
    this.session.history.seal();
    this.requestUpdate();
  }
  scrollToLine(index) {
    const area = this.area;
    if (!area) return;
    const top = index * LINE_HEIGHT;
    const height = area.clientHeight || LINE_HEIGHT * 20;
    if (top < area.scrollTop || top + LINE_HEIGHT > area.scrollTop + height)
      area.scrollTop = Math.max(0, top - Math.floor(height / 3));
    this.onScroll();
  }
  /** Replace `start`..`end` with `insert` as one undo step and select `select` after it. */
  replace(start, end, insert, select) {
    this.session.replace(start, end, insert, select);
  }
  undo() {
    this.session.undo();
  }
  redo() {
    this.session.redo();
  }
  /** After every edit: note the selection, redraw and tell the host. */
  changed(history) {
    const began = performance.now();
    const area = this.area;
    this.selection = [area?.selectionStart ?? 0, area?.selectionEnd ?? 0];
    if (this.find.open) this.find = refind(this.find, this.buffer.text, this.selection[0]);
    else this.requestUpdate();
    this.last.inputMs = performance.now() - began;
    const pane = this;
    this.fire(VBA_CODE_CHANGE_EVENT, {
      ...history && { history },
      get source() {
        return pane.value;
      }
    });
  }
  /** Remember the selection an input starts from. */
  noteSelection() {
    const area = this.area;
    if (area) this.selection = [area.selectionStart, area.selectionEnd];
  }
  onScroll() {
    const area = this.area;
    if (!area) return;
    const layer = this.renderRoot.querySelector(".layer");
    const gutter = this.renderRoot.querySelector(".gutter-layer");
    if (layer) layer.style.transform = `translate(${-area.scrollLeft}px, ${-area.scrollTop}px)`;
    if (gutter) gutter.style.transform = `translateY(${-area.scrollTop}px)`;
    const wanted = visibleWindow(area.scrollTop, area.clientHeight, this.buffer.lines.length);
    const columns = this.measure.columns(area);
    const moved = Math.abs(columns.from - this.columns.from) > 100 && hasLongLine(this.buffer.lines, this.window);
    if (wanted.from < this.window.from || wanted.to > this.window.to || moved) this.requestUpdate();
  }
  openFind(replace) {
    this.finder.open(replace);
  }
  findStep(back) {
    this.finder.step(back);
  }
  /** Where the last selection started (the Find bar searches from it). */
  get anchor() {
    return this.selection[0];
  }
  /** Select `at`..`end` and scroll it into view. */
  select(at, end) {
    const area = this.area;
    if (!area) return;
    area.setSelectionRange(at, end);
    this.selection = [at, end];
    this.scrollToLine(positionOf(this.buffer.starts, at).line - 1);
  }
  firstUpdated() {
    const area = this.area;
    if (area) {
      area.value = this.buffer.text;
      area.setSelectionRange(0, 0);
      area.scrollTop = 0;
    }
  }
  willUpdate(changed) {
    if (changed.has("highlighter")) this.tokens.reset();
  }
  render() {
    const t = this.t;
    const area = this.area;
    const { lines, starts } = this.buffer;
    this.window = visibleWindow(area?.scrollTop ?? 0, area?.clientHeight ?? 0, lines.length);
    this.columns = this.measure.columns(area);
    const drawn = renderLines({
      lines,
      starts,
      window: this.window,
      columns: this.columns,
      tokens: this.tokens,
      highlighter: this.highlighter,
      diagnostics: this.diagnostics,
      debugLines: this.debugLines,
      find: this.find
    });
    this.last.highlightMs = this.tokens.lastMs;
    this.last.highlightLines = this.tokens.lastLines;
    const caret = positionOf(starts, area?.selectionStart ?? this.selection[0]);
    return lit.html`${renderCodeBar({
      procedures: this.procedures,
      current: procedureAt(this.procedures, caret.line),
      caret,
      readOnly: this.readOnly,
      t,
      reveal: (line) => this.reveal(line)
    })}${renderFind(this.find, t, this.readOnly, this.finder.actions)}${renderCodeView({
      numbers: drawn.numbers,
      lines: drawn.lines,
      scrollTop: area?.scrollTop ?? 0,
      scrollLeft: area?.scrollLeft ?? 0,
      label: this.label ? t("codePane", { module: this.label }) : t("editorTitle"),
      readOnly: this.readOnly,
      on: {
        input: (event) => this.session.input(event, this.selection),
        beforeInput: (event) => this.keys.beforeInput(event),
        compose: (event) => this.session.compose(event, this.selection),
        keydown: (event) => this.keys.keydown(event),
        scroll: () => this.onScroll(),
        moved: () => this.requestUpdate(),
        seal: () => this.session.history.seal()
      }
    })}<p id="hint" class="sr-only">${t("codeHint")}</p>`;
  }
};
var defineVbaCodePane = chunkTZF262D7_cjs.definer("office-ui-vba-code-pane", () => OfficeUiVbaCodePane);

// src/vba/editor/debugger.ts
var MAX_WATCHES = 64;
var MAX_EXPRESSION = 1024;
var watchKey = (code) => /^[\p{L}\p{Nd}_]+$/u.test(code) ? code.toLowerCase() : code;
var EditorDebugger = class {
  constructor(update) {
    this.update = update;
  }
  update;
  #points = [];
  lastPoint;
  #finish;
  #headers;
  #watched = /* @__PURE__ */ new Map();
  #results = /* @__PURE__ */ new Map();
  #reader;
  #snapshot;
  #frame = 0;
  get running() {
    return !!this.#headers;
  }
  get snapshot() {
    return this.#snapshot;
  }
  get frame() {
    return this.#frame;
  }
  get current() {
    return this.#snapshot?.stack[this.#frame];
  }
  get breakpoints() {
    return this.#points;
  }
  get watches() {
    return this.#watched;
  }
  /** What a watch that is not itself a listed local came to; undefined until it is known. */
  result(key) {
    return this.#results.get(key);
  }
  toggle(module, line) {
    if (this.running || !module || line < 1 || !Number.isSafeInteger(line)) return;
    const points = this.#points;
    const index = points.findIndex((item) => item.module === module && item.line === line);
    if (index >= 0) this.#points = points.filter((_, i) => i !== index);
    else if (points.length < 1024 && module.length <= 128)
      this.#points = [...points, { module, line }];
    else return;
    this.lastPoint = { module, line, added: index < 0 };
    this.update();
  }
  /** Pauses at a breakpoint only when `text` is True; blank text pauses every time. */
  setCondition(module, line, text) {
    const condition = text.trim() && text;
    if (this.running || text.length > MAX_EXPRESSION) return;
    this.#points = this.#points.map(
      (point) => point.module === module && point.line === line ? { module, line, ...condition && { condition } } : point
    );
    this.update();
  }
  clearBreakpoints(module) {
    if (this.running) return;
    this.lastPoint = void 0;
    this.#points = module ? this.#points.filter((p) => p.module !== module) : [];
    this.update();
  }
  watch(name) {
    const key = watchKey(name);
    if (!this.#watched.delete(key) && this.#watched.size < MAX_WATCHES && this.current?.locals.some((l) => l.name === name))
      this.#watched.set(key, name);
    this.update();
  }
  /** Watches an expression, now or before a run. False when it is empty, too long or one too many. */
  addWatch(text) {
    const code = text.trim();
    const key = watchKey(code);
    if (!code || code.length > MAX_EXPRESSION || /[\r\n]/.test(code)) return false;
    if (!this.#watched.has(key) && this.#watched.size >= MAX_WATCHES) return false;
    this.#watched.set(key, code);
    this.#refresh();
    this.update();
    return true;
  }
  removeWatch(key) {
    if (this.#watched.delete(key)) this.update();
  }
  /** Evaluates the watches that are not simply a listed local of the selected frame. */
  #refresh() {
    this.#results = /* @__PURE__ */ new Map();
    const results = this.#results;
    const locals2 = new Set(this.current?.locals.map((l) => l.name.toLowerCase()));
    const codes = [...this.#watched].filter(([key]) => !locals2.has(key));
    if (!this.#reader || !this.#snapshot || !codes.length) return;
    const asked = this.#reader.evaluate(
      codes.map(([, code]) => code),
      this.#frame
    );
    void asked.then(
      (values) => {
        if (!values || results !== this.#results) return;
        codes.forEach(([key], i) => values[i] && results.set(key, values[i]));
        this.update();
      },
      () => void 0
    );
  }
  /** Prints Immediate code in the selected frame; resolves to what went wrong, if anything. */
  async print(code) {
    return (await this.#reader?.print(code, this.#frame))?.error;
  }
  select(index) {
    const frame = this.#snapshot?.stack[index];
    if (!frame) return;
    this.#frame = index;
    this.#refresh();
    this.update(frame);
  }
  start(headers, breakOnEntry) {
    this.lastPoint = void 0;
    this.#headers = headers;
    this.update();
    return {
      breakOnEntry,
      breakpoints: this.#points.flatMap(({ module, line, condition }) => {
        const offset = headers.get(module.toLowerCase());
        return offset === void 0 ? [] : [{ module, line: line + offset, ...condition && { condition: condition.trim() } }];
      })
    };
  }
  hold(data, signal, reader) {
    const headers = this.#headers;
    if (this.#finish || !headers || signal.aborted) return Promise.resolve("stop");
    const visible = (item) => ({
      ...item,
      line: Math.max(1, item.line - (headers.get(item.module.toLowerCase()) ?? 0))
    });
    if (data.stack.some((frame) => !headers.has(frame.module.toLowerCase())))
      return Promise.resolve("stop");
    this.#snapshot = {
      ...data,
      stack: data.stack.map(visible),
      ...data.deferredFrom ? { deferredFrom: visible(data.deferredFrom) } : {}
    };
    this.#frame = 0;
    this.#reader = reader;
    this.#refresh();
    return new Promise((resolve) => {
      const cancel2 = () => this.resume("stop");
      signal.addEventListener("abort", cancel2, { once: true });
      this.#finish = (command) => {
        signal.removeEventListener("abort", cancel2);
        this.#finish = void 0;
        this.#snapshot = void 0;
        this.#reader = void 0;
        this.#results = /* @__PURE__ */ new Map();
        resolve(command);
        this.update();
      };
      this.update(this.current);
    });
  }
  resume(command) {
    this.#finish?.(command);
  }
  end() {
    this.resume("stop");
    this.#headers = void 0;
    this.update();
  }
  reset() {
    this.lastPoint = void 0;
    this.#points = [];
    this.#watched.clear();
    this.end();
  }
};
function debugKey(event) {
  if (event.defaultPrevented || event.altKey || event.metaKey) return;
  const { key, ctrlKey, shiftKey } = event;
  if (key === "F8") {
    if (!ctrlKey) return shiftKey ? "stepOver" : "stepInto";
    if (shiftKey) return "stepOut";
  }
  if (key === "F9" && ctrlKey === shiftKey) return ctrlKey ? "clear" : "toggle";
  if ((key === "Pause" || key === "Cancel") && ctrlKey && !shiftKey) return "pause";
  return;
}
var SHAPES = {
  stepInto: lit.svg`<path d="M10 2v9 M6 7l4 4 4-4"></path><circle class="fill" cx="10" cy="16" r="2"></circle>`,
  stepOver: lit.svg`<path d="M2 10a8 8 0 0116 0 M14 7l4 4V6"></path><circle class="fill" cx="10" cy="15" r="2"></circle>`,
  stepOut: lit.svg`<path d="M10 12V3 M6 7l4-4 4 4"></path><circle class="fill" cx="10" cy="16" r="2"></circle>`,
  pause: lit.svg`<path class="fill" d="M5 4h3v12H5z M12 4h3v12h-3z"></path>`,
  breakpoint: lit.svg`<circle class="fill" cx="10" cy="10" r="6"></circle>`,
  condition: lit.svg`<circle cx="10" cy="10" r="7"></circle><path d="M7 8.5h6 M7 11.5h6"></path>`,
  clearBreakpoints: lit.svg`<circle cx="8" cy="8" r="5"></circle><path d="M12 12l6 6 M12 18l6-6"></path>`,
  run: lit.svg`<path class="fill" d="M6 4l10 6-10 6z"></path>`,
  reset: lit.svg`<rect class="fill" x="5" y="5" width="10" height="10" rx="1"></rect>`,
  module: lit.svg`<path d="M5 3h7l3 3v11H5z M12 3v3h3 M7.5 9.5h5 M7.5 12h5 M7.5 14.5h3"></path>`,
  class: lit.svg`<path d="M5 3h7l3 3v11H5z M12 3v3h3"></path><circle cx="10" cy="12" r="2.5"></circle>`,
  document: lit.svg`<path d="M3 4h14v12H3z M3 8h14 M8 8v8"></path>`,
  form: lit.svg`<path d="M3 4h14v12H3z M3 7h14 M6 10h8v2H6z"></path>`,
  folder: lit.svg`<path d="M2.5 5.5h5l1.5 1.5h8.5v8.5h-15z"></path>`,
  project: lit.svg`<path d="M3 3h6v6H3z M11 11h6v6h-6z M6 9v5h5"></path>`,
  find: lit.svg`<circle cx="8.5" cy="8.5" r="4.5"></circle><path d="M12 12l5 5"></path>`,
  undo: lit.svg`<path d="M7 5L3 9l4 4 M3 9h9a4 4 0 010 8H9"></path>`,
  redo: lit.svg`<path d="M13 5l4 4-4 4 M17 9H8a4 4 0 000 8h3"></path>`,
  remove: lit.svg`<path d="M4 6h12 M8 6V4h4v2 M6 6l1 11h6l1-11"></path>`,
  explorer: lit.svg`<path d="M3 4h4v4H3z M9 6h8 M5 8v8h4 M9 12h8 M9 16h8"></path>`,
  close: lit.svg`<path d="M5 5l10 10 M15 5L5 15"></path>`,
  collapse: lit.svg`<path d="M5 8l5 5 5-5"></path>`,
  expand: lit.svg`<path d="M5 12l5-5 5 5"></path>`
};
function vbaGlyph(name, className = "glyph") {
  return lit.html`<svg class=${className} viewBox="0 0 20 20" aria-hidden="true">${SHAPES[name]}</svg>`;
}
function moduleGlyph(kind) {
  return vbaGlyph(kind === "standard" ? "module" : kind, `glyph kind-${kind}`);
}
var MSGBOX = {
  critical: lit.svg`<circle class="disc" cx="16" cy="16" r="14"></circle><path class="mark" d="M11 11l10 10 M21 11L11 21"></path>`,
  question: lit.svg`<circle class="disc" cx="16" cy="16" r="14"></circle><path class="mark" d="M12 12.5a4 4 0 117 2.6c-1.6 1.4-3 2-3 4.4"></path><circle class="dot" cx="16" cy="23.5" r="1.6"></circle>`,
  exclamation: lit.svg`<path class="disc" d="M16 3l14 25H2z"></path><path class="mark" d="M16 11v9"></path><circle class="dot" cx="16" cy="24" r="1.6"></circle>`,
  information: lit.svg`<circle class="disc" cx="16" cy="16" r="14"></circle><circle class="dot" cx="16" cy="9.5" r="1.8"></circle><path class="mark" d="M16 14v10"></path>`
};
function msgBoxIcon(icon, label) {
  return lit.html`<svg class="msgbox-icon icon-${icon}" viewBox="0 0 32 32" role="img" aria-label=${label}>${MSGBOX[icon]}</svg>`;
}

// src/vba/editor/debug-panel.ts
var TYPES = {
  0: "Empty",
  1: "Null",
  2: "Integer",
  3: "Long",
  4: "Single",
  5: "Double",
  6: "Currency",
  7: "Date",
  8: "String",
  10: "Error",
  11: "Boolean",
  14: "Decimal",
  17: "Byte",
  20: "LongLong"
};
function display(local) {
  if (local.vt === 8) {
    const odd = local.tailByte === void 0 ? "" : ` + &H${local.tailByte.toString(16).toUpperCase().padStart(2, "0")}`;
    return JSON.stringify(local.value) + (local.truncated ? "\u2026" : odd);
  }
  if (local.vt === 11) return local.value ? "True" : "False";
  return String(local.value ?? TYPES[local.vt]);
}
function evaluationMessage(error, t) {
  const { reason, name = "", number = 0, description = "" } = error;
  if (reason === "name") return t("evaluateName", { name });
  if (reason === "statement") return t("evaluateStatement");
  if (reason === "frame") return t("evaluateFrame");
  if (reason === "limit") return t("evaluateLimit");
  if (reason === "type") return t("evaluateType");
  if (reason === "syntax") return `${t("evaluateSyntax")} ${description}`.trim();
  return t("evaluateError", { number, description });
}
function header(t, watched) {
  return lit.html`<thead
		><tr
			><th scope="col">${t(watched ? "watchExpression" : "localName")}</th
			><th scope="col">${t("localValue")}</th> <th scope="col">${t("localType")}</th></tr
		></thead
	>`;
}
function toggle(title, pinned, disabled, press) {
  return lit.html`<button
		type="button"
		class="watch-toggle"
		aria-label=${title}
		title=${title}
		?disabled=${disabled}
		aria-pressed=${String(pinned)}
		@click=${press}
		>${pinned ? vbaGlyph("close") : lit.html`<span aria-hidden="true">+</span>`}</button
	>`;
}
function locals(debug, t) {
  return lit.html`<table aria-label=${t("locals")}>
		${header(t, false)}
		<tbody
			>${debug.current?.locals.map((item) => {
    const { name } = item;
    const pinned = debug.watches.has(watchKey(name));
    return lit.html`<tr
					><th scope="row"
						>${toggle(
      t(pinned ? "removeWatch" : "addWatch", { name }),
      pinned,
      !pinned && debug.watches.size >= MAX_WATCHES,
      () => debug.watch(name)
    )}<bdi>${name}</bdi></th
					>
					<td><bdi>${display(item)}</bdi></td>
					<td>${TYPES[item.vt]}</td></tr
				>`;
  })}</tbody
		>
	</table>`;
}
function watches(debug, t) {
  const known = new Map(debug.current?.locals.map((item) => [item.name.toLowerCase(), item]));
  const add = (event) => {
    event.preventDefault();
    const input = event.currentTarget.querySelector("input");
    if (debug.addWatch(input.value)) input.value = "";
  };
  const full = debug.watches.size >= MAX_WATCHES;
  return lit.html`<form class="watch-add" @submit=${add}
			><input
				type="text"
				autocomplete="off"
				spellcheck="false"
				maxlength=${MAX_EXPRESSION}
				aria-label=${t("watchExpression")}
				placeholder=${t("watchPlaceholder")}
				?disabled=${full}
			/><button type="submit" ?disabled=${full}>${t("addExpression")}</button></form
		>${debug.watches.size ? lit.html`<table aria-label=${t("watches")}>
						${header(t, true)}
						<tbody
							>${[...debug.watches].map(([key, name]) => {
    const { value, error } = debug.result(key) ?? { value: known.get(key) };
    return lit.html`<tr
									><th scope="row"
										>${toggle(t("removeWatch", { name }), true, false, () => debug.removeWatch(key))}<bdi
											>${name}</bdi
										></th
									>
									<td class=${error ? "failed" : lit.nothing}
										><bdi
											>${error ? evaluationMessage(error, t) : value ? display(value) : t("notAvailable")}</bdi
										></td
									>
									<td>${value ? TYPES[value.vt] : ""}</td></tr
								>`;
  })}</tbody
						>
					</table>` : lit.html`<p>${t("noWatches")}</p>`}`;
}
function renderInspector(debug, t, watched) {
  return lit.html`${renderStack(debug, t)}${watched ? watches(debug, t) : debug.snapshot ? locals(debug, t) : lit.nothing}`;
}
function renderStack(debug, t) {
  const snapshot = debug.snapshot;
  const frame = debug.current;
  if (!snapshot || !frame) return lit.html`<p>${t("pauseToInspect")}</p>`;
  const origin = snapshot.deferredFrom;
  const failure = snapshot.conditionError;
  return lit.html`${failure ? lit.html`<p class="failed" role="alert"
						>${t("conditionFailed", {
    line: (origin ?? snapshot.stack[0] ?? frame).line,
    reason: evaluationMessage(failure, t)
  })}</p
					>` : lit.nothing}<div class="debug-stack">
			<label
				>${t("callStack")}<select
					.value=${live_js.live(String(debug.frame))}
					@change=${(event) => debug.select(event.currentTarget.selectedIndex)}
				>
					${snapshot.stack.map(
    (item, index) => lit.html`<option value=${String(index)} ?selected=${debug.frame === index}
								>${item.module}.${item.procedure} ·
								${t("position", { line: item.line, column: item.column })}</option
							>`
  )}
				</select></label
			>
			${snapshot.reason === "assert" || snapshot.reason === "stop" ? lit.html`<code>${snapshot.reason === "assert" ? "Debug.Assert" : "Stop"}</code>` : lit.nothing}
			${origin ? t("deferredAt", { procedure: origin.procedure, line: origin.line }) : lit.nothing}
			${snapshot.stackTruncated || frame.localsTruncated ? t("incompleteSnapshot") : lit.nothing}
		</div>`;
}
var IMMEDIATE_LINES = 200;
var IMMEDIATE_LINE_LENGTH = 1024;
var clip2 = (line) => line.length > IMMEDIATE_LINE_LENGTH ? `${line.slice(0, IMMEDIATE_LINE_LENGTH)}\u2026` : line;
var INPUT_ROWS = 6;
function fill(input, text = input.value) {
  if (text !== input.value) input.value = text;
  input.rows = Math.min(INPUT_ROWS, text.split("\n").length);
}
var ImmediateLog = class {
  constructor(root) {
    this.root = root;
  }
  root;
  /** The lines shown, oldest first (kept here too, so output before the first render is not lost). */
  kept = [];
  recalled = [];
  recall = -1;
  get lines() {
    return this.kept.map((line) => line.text);
  }
  get log() {
    return this.root()?.querySelector(".immediate-log") ?? null;
  }
  /** Add output (or an echoed statement) at the end. */
  append(text, echo = false) {
    const lines = String(text).replace(/\r\n?/g, "\n").split("\n");
    if (lines.length > 1 && lines.at(-1) === "") lines.pop();
    const added = lines.slice(-IMMEDIATE_LINES).map((line) => ({ text: clip2(line), echo }));
    this.kept.push(...added);
    const dropped = Math.max(0, this.kept.length - IMMEDIATE_LINES);
    this.kept.splice(0, dropped);
    const log = this.log;
    if (!log) return;
    if (log.childElementCount !== this.kept.length - added.length + dropped) return this.sync();
    for (let index = 0; index < dropped; index++) log.firstElementChild?.remove();
    log.append(...added.map((line) => this.node(line)));
    log.scrollTop = log.scrollHeight;
  }
  clear() {
    this.kept = [];
    this.log?.replaceChildren();
  }
  /** Draw the kept lines into a log element that was (re)created. */
  sync() {
    const log = this.log;
    if (!log || log.childElementCount === this.kept.length) return;
    log.replaceChildren(...this.kept.map((line) => this.node(line)));
    log.scrollTop = log.scrollHeight;
  }
  node(line) {
    const node = document.createElement("div");
    node.className = line.echo ? "line echo" : "line";
    node.textContent = line.text;
    return node;
  }
  /** The input line's keys: Enter sends a statement; Up and Down recall earlier ones. */
  onKey(event, send) {
    const input = event.target;
    if (event.isComposing) return;
    if (event.key === "Enter") {
      if (event.shiftKey) return;
      event.preventDefault();
      if (event.ctrlKey) {
        if (input.readOnly) return;
        input.setRangeText("\n", input.selectionStart, input.selectionEnd, "end");
        return fill(input);
      }
      const text = input.value;
      if (!text.trim() || input.readOnly) return;
      this.recalled.push(text);
      this.recall = -1;
      fill(input, "");
      this.append(text, true);
      send(text);
    } else if ((event.key === "ArrowUp" || event.key === "ArrowDown") && this.recalled.length) {
      const edge = event.key === "ArrowUp" ? input.value.slice(0, input.selectionStart) : input.value.slice(input.selectionEnd);
      if (edge.includes("\n")) return;
      event.preventDefault();
      const last = this.recalled.length - 1;
      if (event.key === "ArrowUp")
        this.recall = this.recall < 0 ? last : Math.max(0, this.recall - 1);
      else this.recall = this.recall < 0 || this.recall >= last ? -1 : this.recall + 1;
      fill(input, this.recall < 0 ? "" : this.recalled[this.recall] ?? "");
    }
  }
};
function renderImmediate(t, disabledReason, onKey) {
  return lit.html`<div
			class="immediate-log"
			role="log"
			aria-live="polite"
			aria-labelledby="tab-immediate"
			tabindex="0"
		></div
		><div class="immediate-input"
			><span class="prompt" aria-hidden="true">&gt;</span
			><textarea
				rows="1"
				autocomplete="off"
				spellcheck="false"
				aria-label=${t("immediateInput")}
				aria-describedby=${disabledReason ? "immediate-reason" : lit.nothing}
				placeholder=${disabledReason ? lit.nothing : t("immediatePlaceholder")}
				?readonly=${!!disabledReason}
				aria-disabled=${disabledReason ? "true" : lit.nothing}
				@keydown=${onKey}
				@input=${(event) => fill(event.currentTarget)}
			></textarea
			>${disabledReason ? lit.html`<span id="immediate-reason" class="reason">${disabledReason}</span>` : lit.nothing}</div
		>`;
}
function renderBreakpoints(debug, t, open) {
  if (!debug.breakpoints.length) return lit.html`<p>${t("noBreakpoints")}</p>`;
  return lit.html`<table class="breakpoints" aria-label=${t("breakpoints")}>
		<thead
			><tr
				><th scope="col">${t("breakpoint")}</th><th scope="col">${t("breakpointCondition")}</th></tr
			></thead
		>
		<tbody
			>${debug.breakpoints.map(({ module, line, condition = "" }) => {
    const at = { module, line };
    const typed = ({ currentTarget }) => currentTarget.value;
    const remove = t("removeBreakpoint", at);
    return lit.html`<tr
					><th scope="row"
						><button
							type="button"
							class="watch-toggle"
							aria-label=${remove}
							title=${remove}
							?disabled=${debug.running}
							@click=${() => debug.toggle(module, line)}
							>${vbaGlyph("close")}</button
						><button type="button" @click=${() => open(module, line)}
							>${t("breakpointAt", at)}</button
						></th
					>
					<td
						><input
							type="text"
							autocomplete="off"
							spellcheck="false"
							maxlength=${MAX_EXPRESSION}
							data-point=${`${module}:${line}`}
							aria-label=${t("conditionFor", at)}
							placeholder=${t("conditionPlaceholder")}
							.value=${live_js.live(condition)}
							?disabled=${debug.running}
							@input=${(event) => debug.setCondition(module, line, typed(event))}
							@change=${(event) => debug.setCondition(module, line, typed(event).trim())} /></td
				></tr>`;
  })}</tbody
		>
	</table>`;
}
function tool(glyph, label, enabled, press, extra) {
  return lit.html`<button
		type="button"
		class=${extra.text ? "tool with-text" : "tool"}
		data-tool=${extra.id}
		aria-label=${extra.text ? lit.nothing : label}
		aria-pressed=${extra.pressed === void 0 ? lit.nothing : String(extra.pressed)}
		title=${extra.title ?? label}
		tabindex="-1"
		?disabled=${!enabled}
		@click=${press}
		>${vbaGlyph(glyph, `glyph tool-${glyph}`)}${extra.text ? lit.html`<span>${label}</span>` : lit.nothing}</button
	>`;
}
function debugTools(state, t, actions) {
  const debug = state.debug;
  if (!debug) return lit.nothing;
  const paused = !!debug.snapshot;
  const point = debug.lastPoint;
  const button2 = (glyph, key, action, shortcut, enabled) => tool(glyph, t(key), enabled, () => actions.debugAction(action), {
    id: glyph,
    title: `${t(key)} (${shortcut})`
  });
  return lit.html`${button2("pause", "pauseRun", "pause", "Ctrl+Break", debug.running && !paused)}
		${button2("stepInto", "stepInto", "stepInto", "F8", paused || !state.running && state.hasCode)}
		${button2("stepOver", "stepOver", "stepOver", "Shift+F8", paused)}
		${button2("stepOut", "stepOut", "stepOut", "Ctrl+Shift+F8", paused)}
		<span class="separator" role="separator" aria-orientation="vertical"></span>
		${button2("breakpoint", "toggleBreakpoint", "toggle", "F9", !state.running && state.hasCode)}
		${tool("condition", t("editCondition"), !state.running && state.hasCode, () => actions.debugAction("condition"), { id: "condition" })}
		${button2("clearBreakpoints", "clearBreakpoints", "clear", "Ctrl+Shift+F9", !state.running && !!debug.breakpoints.length)}
		<span role="status" class="breakpoint-note"
			>${point ? t(point.added ? "breakpointSet" : "breakpointRemoved", { module: point.module, line: point.line }) : ""}</span
		>`;
}
function renderToolbar(state, t, actions) {
  const frame = state.debug?.snapshot?.stack[0];
  const removable = state.editable && !!state.module && !state.module.readOnly && state.module.kind !== "document";
  const removeTitle = state.module?.kind === "document" ? t("cannotRemoveDocument") : t("removeModule", { module: state.module?.name ?? "" });
  return lit.html`<div class="toolbar" role="toolbar" aria-label=${t("toolbar")}
		>${tool("explorer", t("showExplorer"), true, actions.toggleExplorer, {
    id: "explorer",
    pressed: state.explorerOpen
  })}<span class="separator" role="separator" aria-orientation="vertical"></span>${tool(
    "module",
    `${t("insert")}: ${t("insertModule")}`,
    state.editable,
    () => actions.insert("standard"),
    {
      id: "insert-module"
    }
  )}${tool(
    "class",
    `${t("insert")}: ${t("insertClassModule")}`,
    state.editable,
    () => actions.insert("class"),
    {
      id: "insert-class"
    }
  )}${tool(
    "remove",
    t("removeModule", { module: state.module?.name ?? "" }),
    removable,
    actions.remove,
    {
      id: "remove",
      title: removeTitle
    }
  )}<span class="separator" role="separator" aria-orientation="vertical"></span
		>${tool("undo", t("undo"), state.editable && state.canUndo, actions.undo, { id: "undo" })}${tool(
    "redo",
    t("redo"),
    state.editable && state.canRedo,
    actions.redo,
    { id: "redo" }
  )}${tool("find", t("find"), state.hasCode, () => actions.find(false), { id: "find" })}${tool(
    "find",
    t("replace"),
    state.hasCode && state.editable,
    () => actions.find(true),
    { id: "replace", text: true }
  )}<span class="separator" role="separator" aria-orientation="vertical"></span>${tool(
    "run",
    frame ? t("continueRun") : t("runSub"),
    !!frame || state.hasCode && !state.running,
    actions.run,
    {
      id: "run",
      text: true,
      title: frame ? `${t("continueRun")} (F5)` : t("runShortcut")
    }
  )}${debugTools(state, t, actions)}${tool("reset", t("reset"), state.running, actions.reset, { id: "reset" })}${state.running ? lit.html`<span class="running" role="status"
						>${frame ? t("pausedAt", { procedure: frame.procedure, line: frame.line }) : t("running")}</span
					>` : lit.nothing}</div
	>`;
}
var KIND_LABEL = {
  standard: "kindStandard",
  class: "kindClass",
  document: "kindDocument",
  form: "kindForm"
};
function renderProperties(state, t, actions) {
  const { module } = state;
  return lit.html`<section class="properties" aria-labelledby="properties-title"
		><h3 id="properties-title">${t("properties", { module: module.name })}</h3
		><div class="property"
			><label for="module-name">${t("nameProperty")}</label
			><input
				id="module-name"
				type="text"
				autocomplete="off"
				spellcheck="false"
				maxlength="31"
				?readonly=${!state.editable || module.readOnly || module.kind === "document"}
				aria-invalid=${state.error ? "true" : "false"}
				aria-describedby=${state.error ? "module-name-error" : lit.nothing}
				.value=${live_js.live(state.draft)}
				@input=${(event) => actions.input(event.target.value)}
				@change=${() => actions.commit()}
				@keydown=${(event) => {
    if (event.key === "Enter") {
      event.preventDefault();
      actions.commit();
    } else if (event.key === "Escape" && state.draft !== module.name) {
      event.preventDefault();
      event.stopPropagation();
      actions.revert();
    }
  }} /></div
		>${state.error ? lit.html`<p id="module-name-error" class="error" role="alert">${state.error}</p>` : lit.nothing}<p
			class="kind"
			>${t(KIND_LABEL[module.kind] ?? "kindStandard")}</p
		></section
	>`;
}
function renderSide(state, t, actions) {
  const { module } = state;
  const name = state.project?.name ?? "";
  return lit.html`<div class="side" id="side" ?hidden=${!state.open}
		><section class="explorer" aria-labelledby="explorer-title"
			><h3 id="explorer-title">${t("projectExplorer", { project: name })}</h3
			><office-ui-vba-project-tree
				.project=${state.project}
				.selected=${state.selected}
				.locale=${state.locale}
				.strings=${state.strings}
				@office-vba-module-select=${(event) => actions.select(event.detail.module)}
				@office-vba-module-open=${(event) => actions.open(event.detail.module)}
			></office-ui-vba-project-tree></section
		>${module ? renderProperties(
    {
      module,
      draft: state.draft ?? module.name,
      error: state.error,
      editable: state.editable
    },
    t,
    actions
  ) : lit.nothing}</div
	>`;
}
var SEVERITY = {
  error: "severityError",
  warning: "severityWarning",
  info: "severityInfo"
};
var where = (problem, t) => `${problem.module.name}: ${t("problemAt", { line: problem.line, column: problem.column })}`;
var MAX_PROBLEMS = 200;
var severityLabel = (severity, t) => t(SEVERITY[severity] ?? "severityError");
function renderProblems(problems, t, open) {
  if (!problems.length) return lit.html`<p class="empty">${t("noProblems")}</p>`;
  const more = problems.length - MAX_PROBLEMS;
  return lit.html`<ul class="problems"
		>${problems.slice(0, MAX_PROBLEMS).map(
    (problem) => lit.html`<li
					><button
						type="button"
						class=${`problem ${Object.hasOwn(SEVERITY, problem.severity) ? problem.severity : "error"}`}
						@click=${() => open(problem)}
						><span class="severity">${severityLabel(problem.severity, t)}</span
						><span class="where">${where(problem, t)}</span
						><span class="message">${problem.message}</span></button
					></li
				>`
  )}${more > 0 ? lit.html`<li class="more">${t("moreProblems", { count: more })}</li>` : ""}</ul
	>`;
}

// src/vba/editor/editor-bottom.ts
function renderBottom(state, t, actions) {
  const errors = state.problems.filter((problem) => problem.severity === "error").length;
  const tab = (id, label) => lit.html`<button
			type="button"
			role="tab"
			id=${`tab-${id}`}
			aria-selected=${String(state.tab === id)}
			aria-controls=${`panel-${id}`}
			tabindex=${state.tab === id ? "0" : "-1"}
			@click=${() => actions.select(id)}
			>${label}</button
		>`;
  const shows = (id) => state.open && state.tab === id;
  const inspector = (id) => lit.html`<div
			id=${`panel-${id}`}
			class="inspector"
			role="tabpanel"
			aria-labelledby=${`tab-${id}`}
			?hidden=${!shows(id)}
		>
			${!shows(id) || !state.debug ? null : id === "breakpoints" ? renderBreakpoints(state.debug, t, actions.openLine) : renderInspector(state.debug, t, id === "watches")}
		</div>`;
  return lit.html`<div class=${state.open ? "bottom" : "bottom closed"} id="bottom"
		><div class="tab-row"
			><div class="tabs" role="tablist"
				>${tab("immediate", t("immediate"))}${tab(
    "errors",
    errors ? `${t("errorList")} (${errors})` : t("errorList")
  )}${state.debug ? [tab("locals", t("locals")), tab("watches", t("watches")), tab("breakpoints", t("breakpoints"))] : null}</div
			><button type="button" class="clear" ?hidden=${!shows("immediate")} @click=${actions.clear}
				>${t("clearImmediate")}</button
			><button
				type="button"
				class="collapse"
				aria-expanded=${String(state.open)}
				aria-controls=${state.debug ? "panel-immediate panel-errors panel-locals panel-watches panel-breakpoints" : "panel-immediate panel-errors"}
				aria-label=${state.open ? t("hidePanel") : t("showPanel")}
				title=${state.open ? t("hidePanel") : t("showPanel")}
				@click=${actions.toggle}
				>${vbaGlyph(state.open ? "collapse" : "expand")}</button
			></div
		><div
			id="panel-immediate"
			class="immediate"
			role="tabpanel"
			aria-labelledby="tab-immediate"
			?hidden=${!shows("immediate")}
			>${renderImmediate(t, state.immediateReason, actions.immediateKey)}</div
		><div id="panel-errors" role="tabpanel" aria-labelledby="tab-errors" ?hidden=${!shows("errors")}
			>${renderProblems(state.problems, t, actions.open)}</div
		>${state.debug ? [inspector("locals"), inspector("watches"), inspector("breakpoints")] : null}</div
	>`;
}

// src/vba/reserved.ts
var VBA_RESERVED_WORDS = new Set(
  `Call Case Close Const Declare DefBool DefByte DefCur DefDate DefDbl DefDec DefInt DefLng
	DefLngLng DefLngPtr DefObj DefSng DefStr DefVar Dim Do Else ElseIf End EndIf Enum Erase Event Exit
	For Friend Function Get Global GoSub GoTo If Implements Input Let Lock Loop LSet Next On Open
	Option Print Private Public Put RaiseEvent ReDim Resume Return RSet Seek Select Set Static Stop
	Sub Type Unlock Wend While With Write Any As ByRef ByVal Each In New Shared Until WithEvents
	Optional ParamArray Preserve Spc Tab Then To AddressOf And Eqv Imp Is Like Mod Not Or TypeOf Xor
	Array Circle InputB LBound Scale UBound Boolean Byte Currency Date Decimal Double Integer Long
	LongLong LongPtr Single String Variant True False Nothing Empty Null Abs CBool CByte CCur CDate
	CDbl CDec CInt CLng CLngLng CLngPtr CSng CStr CVar CVErr Debug DoEvents Fix Int Len LenB Me PSet
	Sgn Attribute CDecl LineInput Rem`.toLowerCase().split(/\s+/)
);
function isVbaReservedWord(name) {
  return VBA_RESERVED_WORDS.has(name.toLowerCase());
}

// src/vba/macros-model.ts
var IDENTIFIER = /^\p{L}[\p{L}\p{Nd}_]*$/u;
function isVbaMacroName(name) {
  return name.length <= 255 && IDENTIFIER.test(name) && !isVbaReservedWord(name);
}
function isVbaModuleName(name, project = "") {
  return name.length <= 31 && IDENTIFIER.test(name) && !isVbaReservedWord(name) && name.toLowerCase() !== project.toLowerCase();
}
function isVbaShortcut(key) {
  return key === "" || /^\p{L}$/u.test(key);
}
var fold = (text) => text.toLocaleLowerCase();
function sortMacros(macros) {
  const collator = new Intl.Collator(void 0, { sensitivity: "base", numeric: true });
  return [...macros].sort(
    (a, b) => collator.compare(a.name, b.name) || collator.compare(a.qualifiedName, b.qualifiedName)
  );
}
function macroLabel(macro, macros) {
  const name = fold(macro.name);
  const shared = macros.some((other) => other !== macro && fold(other.name) === name);
  return shared ? macro.qualifiedName : macro.name;
}
function filterMacros(macros, typed) {
  const query = fold(typed.trim());
  if (!query) return macros;
  return macros.filter(
    (macro) => fold(macro.name).startsWith(query) || fold(macro.qualifiedName).startsWith(query)
  );
}
function matchMacro(macros, typed, picked = null) {
  const query = fold(typed.trim());
  if (!query) return null;
  if (picked && macros.includes(picked)) {
    if (fold(picked.name) === query || fold(picked.qualifiedName) === query) return picked;
  }
  return macros.find((macro) => fold(macro.qualifiedName) === query) ?? macros.find((macro) => fold(macro.name) === query) ?? null;
}
var on = { enabled: true };
var off = (reason) => reason ? { enabled: false, reason } : { enabled: false };
function macrosCommands(model, typed, t, picked = null) {
  const match = matchMacro(model.macros, typed, picked);
  const name = typed.trim();
  const runReason = model.disabledReason ?? t("macrosDisabled");
  const editReason = model.editDisabledReason ?? model.disabledReason ?? t("macrosDisabled");
  const editable = (needsMatch) => {
    if (!model.canEdit) return off(editReason);
    if (match?.readOnly) return off();
    return !match ? off() : on;
  };
  let create;
  if (!model.canEdit) create = off(editReason);
  else if (!name || match) create = off(match ? t("createNeedsNewName") : void 0);
  else if (!isVbaMacroName(name)) create = off(t("invalidMacroName"));
  else create = on;
  return {
    run: !model.canRun ? off(runReason) : match ? on : off(),
    stepInto: !model.canDebug ? off(model.editDisabledReason ?? t("stepIntoUnavailable")) : !model.canRun ? off(runReason) : match ? on : off(),
    edit: editable(),
    create,
    delete: editable(),
    options: editable()
  };
}

// src/vba/editor/editor-keys.ts
function roveFocus(event, items, vertical = false) {
  const enabled = items.filter((item) => !item.disabled);
  if (!enabled.length) return false;
  const root = enabled[0].getRootNode();
  const at = enabled.indexOf(chunkRC3VAESC_cjs.modalActiveElement(root));
  const next = vertical ? "ArrowDown" : "ArrowRight";
  const previous = vertical ? "ArrowUp" : "ArrowLeft";
  let target;
  if (event.key === next) target = enabled[(at + 1) % enabled.length];
  else if (event.key === previous) target = enabled[(at - 1 + enabled.length) % enabled.length];
  else if (event.key === "Home") target = enabled[0];
  else if (event.key === "End") target = enabled.at(-1);
  if (!target) return false;
  event.preventDefault();
  keepTabStop(items, target);
  target.focus();
  return true;
}
function keepTabStop(items, current) {
  const enabled = items.filter((item) => !item.disabled);
  const stop = current && enabled.includes(current) ? current : enabled[0];
  for (const item of items) item.tabIndex = item === stop ? 0 : -1;
}
function editorRegions(root, code) {
  return [
    root.querySelector("office-ui-vba-project-tree"),
    code,
    root.querySelector(".bottom"),
    root.querySelector(".toolbar"),
    root.querySelector('slot[name="macro-trust"]')?.assignedElements().find(
      (element) => element.localName === "office-ui-vba-trust-bar"
    )
  ].filter((region) => !!region && !region.closest("[hidden]"));
}
function focusRegion(region) {
  if (!region) return;
  if (region.localName === "office-ui-vba-code-pane")
    region.focusCode();
  else if (region.localName === "office-ui-vba-project-tree")
    region.shadowRoot?.querySelector('[tabindex="0"]')?.focus();
  else if (region.localName === "office-ui-vba-trust-bar")
    region.focusConsent();
  else region.querySelector('[tabindex="0"], button:not([disabled])')?.focus();
}
function roveEditor(root, event) {
  const doc = root.ownerDocument ?? document;
  const active = chunkRC3VAESC_cjs.modalActiveElement(doc);
  for (const [list, items] of [
    [".toolbar", ".toolbar .tool"],
    [".tabs", '.tabs [role="tab"]']
  ]) {
    const container = root.querySelector(list);
    if (!container || !active || !chunkRC3VAESC_cjs.containsComposed(container, active)) continue;
    const handled = roveFocus(event, [...root.querySelectorAll(items)]);
    if (handled && list === ".tabs") chunkRC3VAESC_cjs.modalActiveElement(doc)?.click();
    return handled;
  }
  return false;
}
function regionOf(regions, active) {
  return regions.findIndex((region) => !!region && chunkRC3VAESC_cjs.containsComposed(region, active));
}
function trapTab(event, panel) {
  if (event.key !== "Tab" || event.defaultPrevented) return;
  const stops = chunkRC3VAESC_cjs.modalFocusableElements(panel);
  if (!stops.length) return;
  const active = chunkRC3VAESC_cjs.modalActiveElement(panel.getRootNode());
  const first = stops[0];
  const last = stops.at(-1);
  if (event.shiftKey && (active === first || active === panel)) {
    event.preventDefault();
    last.focus();
  } else if (!event.shiftKey && active === last) {
    event.preventDefault();
    first.focus();
  }
}
function fromNestedModal(event, window) {
  for (const node of event.composedPath()) {
    if (node === window) return false;
    if (!(node instanceof Element)) continue;
    if (node.localName === "office-ui-message-dialog" || node.matches('dialog[open], [aria-modal="true"], [role="alertdialog"]'))
      return true;
  }
  return false;
}
var STEP = 16;
var BIG_STEP = 64;
var clampSize = (value, min, max) => Math.round(Math.min(Math.max(value, min), Math.max(min, max)));
function splitterKey(input, event) {
  const step2 = event.shiftKey ? BIG_STEP : STEP;
  const grow = input.inverted ? -step2 : step2;
  const keys = input.orientation === "vertical" ? { ArrowRight: grow, ArrowLeft: -grow } : { ArrowDown: grow, ArrowUp: -grow };
  if (event.key === "Home") return input.min;
  if (event.key === "End") return input.max;
  const delta = keys[event.key];
  return delta === void 0 ? null : clampSize(input.value + delta, input.min, input.max);
}
function renderSplitter(input) {
  const onKey = (event) => {
    const next = splitterKey(input, event);
    if (next === null) return;
    event.preventDefault();
    input.change(next);
  };
  const onDown = (event) => {
    if (event.button !== 0) return;
    const handle = event.currentTarget;
    event.preventDefault();
    handle.focus();
    handle.setPointerCapture?.(event.pointerId);
    const start = input.orientation === "vertical" ? event.clientX : event.clientY;
    const from = input.value;
    const move = (moved) => {
      const at = input.orientation === "vertical" ? moved.clientX : moved.clientY;
      const delta = input.inverted ? start - at : at - start;
      input.change(clampSize(from + delta, input.min, input.max));
    };
    const up = () => {
      handle.removeEventListener("pointermove", move);
      handle.removeEventListener("pointerup", up);
      handle.removeEventListener("pointercancel", up);
    };
    handle.addEventListener("pointermove", move);
    handle.addEventListener("pointerup", up);
    handle.addEventListener("pointercancel", up);
  };
  return lit.html`<div
		class=${`splitter ${input.orientation}`}
		role="separator"
		tabindex="0"
		aria-orientation=${input.orientation}
		aria-label=${input.label}
		aria-controls=${input.controls}
		aria-valuenow=${input.value}
		aria-valuemin=${input.min}
		aria-valuemax=${input.max}
		@keydown=${onKey}
		@pointerdown=${onDown}
	></div>`;
}

// src/vba/editor/editor-view.ts
var SIDE_SIZE = { min: 160, max: 640, initial: 256 };
var BOTTOM_SIZE = { min: 64, max: 640, initial: 144 };
function renderPanes(input) {
  const { t } = input;
  const shown = input.modules.some((module) => module.id === input.active);
  return lit.html`${input.locked ? lit.html`<div class="notice" role="note"
					><strong>${t("lockedTitle")}</strong><p>${t("lockedMessage")}</p></div
				>` : shown ? lit.nothing : lit.html`<p class="notice" role="note">${t("noModule")}</p>`}${repeat_js.repeat(
    input.modules,
    (module) => module.id,
    (module) => lit.html`<office-ui-vba-code-pane
				data-module=${module.id}
				?hidden=${module.id !== input.active}
				?read-only=${!input.editable || module.readOnly}
				label=${module.name}
				locale=${input.locale}
				.strings=${input.strings}
				.value=${module.source}
				.highlighter=${input.highlighter}
				.procedures=${module.procedures ?? []}
				.diagnostics=${module.diagnostics ?? []}
				.debugLines=${input.debug ? {
      points: new Set(
        input.debug.breakpoints.filter((p) => p.module === module.name).map((p) => p.line)
      ),
      conditions: new Set(
        input.debug.breakpoints.filter((p) => p.module === module.name && p.condition).map((p) => p.line)
      ),
      current: input.debug.current?.module.toLowerCase() === module.name.toLowerCase() ? input.debug.current.line : 0,
      ...!input.running && {
        toggle: (line) => input.debug?.toggle(module.name, line)
      }
    } : null}
			></office-ui-vba-code-pane>`
  )}`;
}
function renderEditorView(input) {
  const { t } = input;
  const sizes = `--_side: ${input.sideWidth}px; --_bottom: ${input.bottomHeight}px`;
  return lit.html`<div
		class="window"
		role=${input.modal ? "dialog" : "region"}
		aria-modal=${input.modal ? "true" : lit.nothing}
		aria-labelledby="title"
		style=${sizes}
		><header class="title"
			><h2 id="title">${input.title}</h2>${input.modal ? lit.html`<button
							type="button"
							class="close"
							aria-label=${t("close")}
							title=${t("close")}
							@click=${input.close}
							>${vbaGlyph("close")}</button
						>` : lit.nothing}</header
		>${input.toolbar}<slot name="macro-trust"></slot>${input.banner ? lit.html`<p class="banner" role="note">${input.banner}</p>` : lit.nothing}<div class="body"
			>${input.side}${input.explorerOpen ? renderSplitter({
    orientation: "vertical",
    value: input.sideWidth,
    ...SIDE_SIZE,
    label: t("resizeExplorer"),
    controls: "side",
    change: input.resizeSide
  }) : lit.nothing}<div class="panes" @office-vba-code-change=${input.codeChange}>${input.panes}</div></div
		>${input.bottomOpen ? renderSplitter({
    orientation: "horizontal",
    value: input.bottomHeight,
    ...BOTTOM_SIZE,
    label: t("resizeBottom"),
    controls: "bottom",
    inverted: true,
    change: input.resizeBottom
  }) : lit.nothing}${input.bottom}</div
	>`;
}

// raw-css:src/vba/editor/vba-editor.css?raw
var vba_editor_default = "/* The VBA editor window: title, toolbar, explorer and properties beside the code panes, the\n   Immediate window and the error list below. The host sizes it; `modal` fills the viewport. */\n:host {\n	display: block;\n	height: 100%;\n	min-height: 24rem;\n	container-type: inline-size;\n	color: var(--office-foreground);\n	font: var(--office-font-size) / 1.3 var(--office-font);\n}\n:host([hidden]) {\n	display: none !important;\n}\n:host([modal]) {\n	position: fixed;\n	inset: 0;\n	z-index: calc(var(--office-z-popover) + 100);\n	height: auto;\n	padding: var(--office-space-4);\n	background: var(--office-overlay);\n}\n.window {\n	box-sizing: border-box;\n	display: flex;\n	flex-direction: column;\n	height: 100%;\n	min-height: 0;\n	border: var(--office-border-width) solid var(--office-border);\n	background: var(--office-background);\n}\n:host([modal]) .window {\n	border-radius: var(--office-radius-lg);\n	box-shadow: var(--office-shadow-lg);\n	overflow: hidden;\n}\n.title {\n	display: flex;\n	align-items: center;\n	gap: var(--office-space-2);\n	padding: var(--office-space-1) var(--office-space-3);\n	border-bottom: var(--office-border-width) solid var(--office-border);\n	background: var(--office-surface);\n}\n.title h2 {\n	flex: 1 1 auto;\n	margin: 0;\n	overflow: hidden;\n	font-size: var(--office-font-size);\n	font-weight: 600;\n	text-overflow: ellipsis;\n	white-space: nowrap;\n}\n.toolbar {\n	display: flex;\n	flex-wrap: wrap;\n	align-items: center;\n	gap: var(--office-space-0-5, 2px);\n	padding: var(--office-space-1) var(--office-space-2);\n	border-bottom: var(--office-border-width) solid var(--office-border);\n}\n.separator {\n	align-self: stretch;\n	width: var(--office-border-width);\n	margin: var(--office-space-1) var(--office-space-1);\n	background: var(--office-border);\n}\nbutton {\n	box-sizing: border-box;\n	display: inline-flex;\n	align-items: center;\n	gap: var(--office-space-1);\n	min-width: var(--office-control-height);\n	min-height: var(--office-control-height);\n	padding: 0 var(--office-space-1-5);\n	border: var(--office-border-width) solid transparent;\n	border-radius: var(--office-radius);\n	background: transparent;\n	color: inherit;\n	font: inherit;\n	cursor: pointer;\n	touch-action: manipulation;\n}\nbutton:hover:not(:disabled) {\n	background: var(--office-surface);\n}\nbutton:disabled {\n	color: var(--office-muted-foreground);\n	cursor: default;\n}\nbutton[aria-pressed='true'] {\n	background: var(--office-selected);\n}\nbutton:focus-visible,\n[tabindex='0']:focus-visible,\ninput:focus-visible,\ntextarea:focus-visible {\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: calc(-1 * var(--office-focus-width));\n}\n.glyph {\n	flex: none;\n	width: var(--office-icon-size-md);\n	height: var(--office-icon-size-md);\n	fill: none;\n	stroke: currentColor;\n	stroke-width: var(--office-icon-stroke);\n	stroke-linecap: round;\n	stroke-linejoin: round;\n}\n.glyph .fill {\n	fill: currentColor;\n	stroke: none;\n}\n.tool-run {\n	color: var(--office-vba-run, light-dark(#107c10, #6ccb5f));\n}\n.tool-breakpoint,\n.tool-condition,\n.tool-clearBreakpoints {\n	color: var(--office-danger);\n}\n.breakpoint-note {\n	position: absolute;\n	width: 1px;\n	height: 1px;\n	overflow: hidden;\n	clip-path: inset(50%);\n}\n.tool-stepInto,\n.tool-stepOver,\n.tool-stepOut,\n.tool-reset {\n	color: var(--office-accent-ink);\n}\nbutton:disabled .glyph {\n	color: var(--office-muted-foreground);\n}\n.running {\n	margin-inline-start: var(--office-space-2);\n	color: var(--office-muted-foreground);\n}\n.banner {\n	margin: 0;\n	padding: var(--office-space-1-5) var(--office-space-3);\n	border-bottom: var(--office-border-width) solid var(--office-notice-border);\n	background: var(--office-notice-background);\n	color: var(--office-notice-foreground);\n}\n.body {\n	display: flex;\n	flex: 1 1 auto;\n	min-height: 0;\n}\n.side {\n	display: flex;\n	flex: none;\n	flex-direction: column;\n	/* The splitter sets the width; the code keeps at least half the window (at 200% zoom too). */\n	width: var(--_side, 16rem);\n	max-width: 50%;\n	min-height: 0;\n}\n.side[hidden] {\n	display: none;\n}\n.explorer {\n	display: flex;\n	flex: 1 1 auto;\n	flex-direction: column;\n	min-height: 0;\n}\nh3 {\n	margin: 0;\n	padding: var(--office-space-1) var(--office-space-2);\n	border-bottom: var(--office-border-width) solid var(--office-border);\n	background: var(--office-surface);\n	font-size: var(--office-font-size-sm);\n	font-weight: 600;\n}\noffice-ui-vba-project-tree {\n	flex: 1 1 auto;\n}\n.properties {\n	flex: none;\n	border-top: var(--office-border-width) solid var(--office-border);\n}\n.property {\n	display: grid;\n	grid-template-columns: auto 1fr;\n	align-items: center;\n	gap: var(--office-space-2);\n	padding: var(--office-space-2);\n}\n.property input {\n	box-sizing: border-box;\n	min-width: 0;\n	min-height: var(--office-control-height);\n	padding: 0 var(--office-space-1-5);\n	border: var(--office-border-width) solid var(--office-control-border);\n	border-radius: var(--office-radius);\n	background: var(--office-background);\n	color: var(--office-foreground);\n	font: inherit;\n}\n.properties .error,\n.properties .kind {\n	margin: 0;\n	padding: 0 var(--office-space-2) var(--office-space-2);\n}\n.properties .error {\n	color: var(--office-danger);\n}\n.properties .kind {\n	color: var(--office-muted-foreground);\n}\n.panes {\n	position: relative;\n	display: flex;\n	flex: 1 1 auto;\n	flex-direction: column;\n	min-width: 0;\n	min-height: 0;\n}\noffice-ui-vba-code-pane {\n	flex: 1 1 auto;\n}\n.notice {\n	margin: auto;\n	padding: var(--office-space-4);\n	max-width: 28rem;\n	color: var(--office-muted-foreground);\n	text-align: center;\n}\n.notice p {\n	margin: var(--office-space-2) 0 0;\n}\n.bottom {\n	display: flex;\n	flex: none;\n	flex-direction: column;\n	height: var(--_bottom, 9rem);\n	max-height: 45%;\n	min-height: 0;\n}\n.bottom.closed {\n	height: auto;\n	border-top: var(--office-border-width) solid var(--office-border);\n}\n/* The splitters: a thin line with a wider grip, focusable and draggable. */\n.splitter {\n	position: relative;\n	flex: none;\n	background: var(--office-border);\n	touch-action: none;\n}\n.splitter.vertical {\n	width: var(--office-border-width);\n	cursor: col-resize;\n}\n.splitter.horizontal {\n	height: var(--office-border-width);\n	cursor: row-resize;\n}\n.splitter::before {\n	content: '';\n	position: absolute;\n	inset: -3px;\n}\n.splitter:hover,\n.splitter:focus-visible {\n	background: var(--office-accent);\n	outline: none;\n	box-shadow: 0 0 0 2px var(--office-accent);\n}\n.collapse {\n	margin-inline-start: var(--office-space-1);\n}\n.immediate:not([hidden]) {\n	display: flex;\n	flex-direction: column;\n	overflow: hidden;\n}\n.immediate-input {\n	display: flex;\n	flex: none;\n	flex-wrap: wrap;\n	align-items: center;\n	gap: var(--office-space-1);\n	padding: var(--office-space-0-5, 2px) var(--office-space-2);\n	border-top: var(--office-border-width) solid var(--office-border);\n	font:\n		13px / 19px ui-monospace,\n		'Cascadia Mono',\n		Consolas,\n		'Courier New',\n		monospace;\n}\n.immediate-input .prompt {\n	color: var(--office-muted-foreground);\n}\n.immediate-input textarea {\n	flex: 1 1 12rem;\n	min-width: 0;\n	min-height: var(--office-control-height);\n	box-sizing: border-box;\n	padding: var(--office-space-1);\n	resize: none;\n	border: var(--office-border-width) solid transparent;\n	border-radius: var(--office-radius);\n	background: transparent;\n	color: inherit;\n	font: inherit;\n}\n.immediate-input textarea:focus-visible {\n	border-color: var(--office-control-border);\n}\n.immediate-input textarea[aria-disabled='true'] {\n	cursor: not-allowed;\n}\n.immediate-input .reason {\n	flex: 1 1 100%;\n	color: var(--office-muted-foreground);\n	font: var(--office-font-size-sm) / 1.3 var(--office-font);\n}\n.tab-row {\n	display: flex;\n	align-items: center;\n	padding: 0 var(--office-space-2);\n	border-bottom: var(--office-border-width) solid var(--office-border);\n	background: var(--office-surface);\n}\n.tab-row .clear[hidden] {\n	display: none;\n}\n.tabs {\n	display: flex;\n	flex: 1 1 auto;\n	overflow-x: auto;\n	white-space: nowrap;\n}\n.inspector p,\n.debug-stack {\n	margin: 0;\n	padding: var(--office-space-1) var(--office-space-2);\n}\n.debug-stack,\n.debug-stack label {\n	display: flex;\n	flex-wrap: wrap;\n	align-items: center;\n	gap: var(--office-space-2);\n}\n.debug-stack label {\n	min-width: 0;\n}\n.debug-stack select {\n	min-width: 0;\n	max-width: 100%;\n	color: var(--office-foreground);\n	background: var(--office-background);\n	font: inherit;\n	border: var(--office-border-width) solid var(--office-border);\n	border-radius: var(--office-radius);\n	padding: var(--office-space-1);\n}\n.watch-add {\n	display: flex;\n	gap: var(--office-space-1);\n	padding: var(--office-space-1) var(--office-space-2);\n}\n.inspector input {\n	box-sizing: border-box;\n	flex: 1 1 12rem;\n	min-width: 0;\n	min-height: var(--office-control-height);\n	padding: 0 var(--office-space-1);\n	border: var(--office-border-width) solid var(--office-control-border);\n	border-radius: var(--office-radius);\n	background: var(--office-background);\n	color: var(--office-foreground);\n	font-family: ui-monospace, Consolas, monospace;\n}\n.breakpoints input {\n	width: 100%;\n}\n.inspector .failed {\n	color: var(--office-danger);\n}\n.inspector table {\n	border-collapse: collapse;\n	table-layout: fixed;\n	width: 100%;\n}\n.inspector th,\n.inspector td {\n	text-align: start;\n	padding: 0 var(--office-space-2);\n	border: var(--office-border-width) solid var(--office-border);\n	overflow-wrap: anywhere;\n}\n.inspector thead th {\n	position: sticky;\n	top: 0;\n	padding-block: var(--office-space-1);\n	background: var(--office-surface);\n}\n.inspector thead th:nth-child(2) {\n	width: 50%;\n}\n.inspector tbody {\n	font-family: ui-monospace, Consolas, monospace;\n}\n.inspector tbody th {\n	font-weight: 400;\n}\n.inspector td {\n	white-space: pre-wrap;\n}\n.watch-toggle {\n	justify-content: center;\n	margin-inline-end: var(--office-space-1);\n	color: var(--office-accent-ink);\n}\n[role='tab'] {\n	border-radius: 0;\n	border-bottom: 2px solid transparent;\n}\n[role='tab'][aria-selected='true'] {\n	border-bottom-color: var(--office-accent);\n	font-weight: 600;\n}\n[role='tabpanel'] {\n	flex: 1 1 auto;\n	min-height: 0;\n	overflow: auto;\n}\n[role='tabpanel'][hidden] {\n	display: none;\n}\n.immediate-log {\n	box-sizing: border-box;\n	flex: 1 1 auto;\n	min-height: 0;\n	overflow: auto;\n	margin: 0;\n	padding: var(--office-space-1) var(--office-space-2);\n	font:\n		13px / 19px ui-monospace,\n		'Cascadia Mono',\n		Consolas,\n		'Courier New',\n		monospace;\n	white-space: pre-wrap;\n	overflow-wrap: anywhere;\n}\n.problems {\n	margin: 0;\n	padding: 0;\n	list-style: none;\n}\n.problem {\n	display: flex;\n	width: 100%;\n	justify-content: flex-start;\n	gap: var(--office-space-2);\n	border-radius: 0;\n	text-align: start;\n}\n.problem .severity {\n	flex: none;\n	width: 6rem;\n	font-weight: 600;\n}\n.problem.error .severity {\n	color: var(--office-danger);\n}\n.problem .where {\n	flex: none;\n	color: var(--office-muted-foreground);\n}\n.immediate-log .echo {\n	color: var(--office-muted-foreground);\n}\n.problems .more {\n	padding: var(--office-space-1) var(--office-space-2);\n	color: var(--office-muted-foreground);\n}\n.empty {\n	margin: 0;\n	padding: var(--office-space-2);\n	color: var(--office-muted-foreground);\n}\n@container (max-width: 40rem) {\n	.body {\n		flex-direction: column;\n	}\n	.side {\n		width: auto;\n		max-width: none;\n		max-height: 40%;\n		border-bottom: var(--office-border-width) solid var(--office-border);\n	}\n	/* Stacked: the side has no width to drag. */\n	.splitter.vertical {\n		display: none;\n	}\n	.properties {\n		display: none;\n	}\n	.bottom:not(.closed) {\n		height: min(var(--_bottom, 7rem), 7rem);\n	}\n}\n@media (max-width: 40rem) {\n	:host([modal]) {\n		padding: 0;\n	}\n	:host([modal]) .window {\n		border-radius: 0;\n	}\n}\n@media (pointer: coarse) {\n	button,\n	.property input,\n	.inspector input,\n	.immediate-input textarea {\n		min-height: var(--office-target-size-touch);\n		min-width: var(--office-target-size-touch);\n	}\n}\n@media (forced-colors: active) {\n	.window,\n	.title,\n	.toolbar,\n	.side,\n	.bottom,\n	.tab-row,\n	h3,\n	.immediate-input {\n		border-color: CanvasText;\n	}\n	.splitter {\n		background: CanvasText;\n	}\n	.splitter:hover,\n	.splitter:focus-visible {\n		forced-color-adjust: none;\n		background: Highlight;\n		box-shadow: 0 0 0 2px Highlight;\n	}\n	button[aria-pressed='true'],\n	[role='tab'][aria-selected='true'] {\n		forced-color-adjust: none;\n		background: Highlight;\n		color: HighlightText;\n		border-bottom-color: HighlightText;\n	}\n	button:disabled,\n	button:disabled .glyph {\n		color: GrayText;\n	}\n	.tool-run,\n	.tool-reset {\n		color: ButtonText;\n	}\n	.banner {\n		border-color: CanvasText;\n		background: Canvas;\n		color: CanvasText;\n	}\n}\n";

// src/vba/editor/editor-base.ts
var VBA_EDITOR_EVENTS = {
  /** `{ module, source }` after each edit of a module's code (`source` is built when read). */
  sourceChange: "office-vba-source-change",
  /** `{ kind: 'standard' | 'class' }` */
  insert: "office-vba-module-insert",
  /** `{ module }`, after the user confirmed. */
  remove: "office-vba-module-remove",
  /** `{ module, name }`, a valid name no other module (and not the project) has. */
  rename: "office-vba-module-rename",
  /** `{ module, procedure }`: Run Sub (F5); `procedure` is the one the caret is in, or null. */
  run: "office-vba-run",
  stepInto: "office-vba-step-into",
  pause: "office-vba-pause",
  reset: "office-vba-reset",
  /** `{ text }`: a statement typed in the Immediate window (`?expr` prints), for the host to run. */
  immediate: "office-vba-immediate",
  close: "office-vba-editor-close"
};
var VbaEditorBase = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static styles = chunkYKQC6SDC_cjs.controlStyles(vba_editor_default);
  static properties = {
    project: { attribute: false },
    active: { type: String },
    highlighter: { attribute: false },
    running: chunkYKQC6SDC_cjs.flag,
    modal: chunkYKQC6SDC_cjs.flag,
    immediateDisabledReason: { type: String, attribute: "immediate-disabled-reason" },
    note: { type: String },
    locale: { type: String },
    strings: { attribute: false },
    explorerOpen: { state: true },
    tab: { state: true },
    selected: { state: true },
    nameDraft: { state: true },
    nameError: { state: true },
    sideWidth: { state: true },
    bottomHeight: { state: true },
    bottomOpen: { state: true }
  };
  opened = [];
  returnFocus = null;
  immediateLog = new ImmediateLog(() => this.renderRoot);
  /** Undo and redo availability as last drawn: a keystroke redraws the editor only when it changes. */
  history = "";
  constructor() {
    super();
    this.project = null;
    this.active = "";
    this.highlighter = null;
    this.running = false;
    this.modal = false;
    this.immediateDisabledReason = "";
    this.note = "";
    this.locale = "";
    this.strings = null;
    this.explorerOpen = true;
    this.tab = "immediate";
    this.selected = "";
    this.nameDraft = null;
    this.nameError = "";
    this.sideWidth = SIDE_SIZE.initial;
    this.bottomHeight = BOTTOM_SIZE.initial;
    this.bottomOpen = true;
    this.addEventListener("keydown", (event) => this.onKey(event));
  }
  get t() {
    return vbaTranslator(vbaUiStrings(this.locale, this.strings));
  }
  get modules() {
    return this.project && !this.project.locked ? this.project.modules : [];
  }
  module(id) {
    return this.modules.find((module) => module.id === id) ?? null;
  }
  get editable() {
    return !!this.project && !this.project.locked && !this.project.readOnly;
  }
  /** The code pane of the module on show. */
  get codePane() {
    return this.renderRoot.querySelector(
      `office-ui-vba-code-pane[data-module="${CSS.escape(this.active)}"]`
    );
  }
  /** The Immediate window's lines, oldest first. */
  get immediateLines() {
    return this.immediateLog.lines;
  }
  /** Add Debug.Print output; the window keeps the last `IMMEDIATE_LINES` (200) lines. */
  appendImmediate(text) {
    this.immediateLog.append(text);
  }
  clearImmediate() {
    this.immediateLog.clear();
  }
  /** Show a module's code: at a 1-based line when given, else where it was (the top at first). */
  openModule(id, line, column) {
    if (!this.module(id)) return;
    this.active = id;
    this.selected = id;
    if (line !== void 0) this.codePane?.reveal(line, column);
    else this.codePane?.focusCode();
  }
  willUpdate(changed) {
    const ids = new Set(this.modules.map((module) => module.id));
    if (this.active && this.project && !ids.has(this.active)) this.active = "";
    if (!this.active && changed.has("project"))
      this.active = this.modules.find((m) => m.kind !== "document")?.id ?? this.modules[0]?.id ?? "";
    this.opened = this.opened.filter((id) => ids.has(id));
    if (this.active && !this.opened.includes(this.active))
      this.opened = [...this.opened, this.active];
    if (!this.selected || !ids.has(this.selected)) this.selected = this.active;
    if (changed.has("selected")) {
      this.nameDraft = null;
      this.nameError = "";
    }
    if (changed.has("modal") && this.modal) {
      const active = chunkRC3VAESC_cjs.modalActiveElement(this.ownerDocument);
      this.returnFocus = active instanceof HTMLElement && !this.contains(active) ? active : null;
    }
  }
  updated(changed) {
    const tools = [...this.renderRoot.querySelectorAll(".toolbar .tool")];
    keepTabStop(
      tools,
      tools.find((tool2) => tool2.tabIndex === 0)
    );
    this.immediateLog.sync();
    const pane = this.codePane;
    this.history = `${!!pane?.canUndo}${!!pane?.canRedo}`;
    if (changed.has("modal") && this.modal) this.codePane?.focusCode();
    else if (changed.has("modal") && changed.get("modal")) this.restoreFocus();
  }
  disconnectedCallback() {
    super.disconnectedCallback();
    if (this.modal) this.restoreFocus();
  }
  restoreFocus() {
    const target = this.returnFocus;
    this.returnFocus = null;
    if (target?.isConnected) target.focus();
  }
  run() {
    if (!this.active || this.running || this.project?.locked) return;
    const procedure = this.codePane?.currentProcedure?.name ?? null;
    this.fire(VBA_EDITOR_EVENTS.run, { module: this.active, procedure });
  }
  async confirmRemove() {
    const module = this.module(this.selected);
    if (!module || module.readOnly || !this.editable || module.kind === "document") return;
    const sure = await chunkJRDBDVHA_cjs.confirmDialog({
      title: this.t("removeTitle"),
      message: this.t("removeMessage", { module: module.name }),
      confirmLabel: this.t("removeConfirm"),
      cancelLabel: this.t("cancel"),
      tone: "danger",
      host: this
    });
    if (sure && this.editable && this.module(module.id) === module)
      this.fire(VBA_EDITOR_EVENTS.remove, { module: module.id });
  }
  commitName() {
    const module = this.module(this.selected);
    const name = (this.nameDraft ?? "").trim();
    if (!module || !this.editable || module.readOnly || module.kind === "document" || this.nameDraft === null || name === module.name)
      return;
    const taken = this.modules.some(
      (other) => other.id !== module.id && other.name.toLowerCase() === name.toLowerCase()
    );
    const project = this.project?.name ?? "";
    if (project && name.toLowerCase() === project.toLowerCase())
      this.nameError = this.t("duplicateModuleName", { name });
    else if (!isVbaModuleName(name, project)) this.nameError = this.t("invalidModuleName");
    else if (taken) this.nameError = this.t("duplicateModuleName", { name });
    else {
      this.nameError = "";
      this.nameDraft = null;
      this.fire(VBA_EDITOR_EVENTS.rename, { module: module.id, name });
    }
  }
  onKey(event) {
    const root = this.renderRoot;
    const window = root.querySelector(".window");
    if (fromNestedModal(event, window)) return;
    if (this.debugShortcut(event)) return;
    if (event.key === "F5" && !event.ctrlKey && !event.metaKey && !event.altKey && !event.shiftKey) {
      event.preventDefault();
      event.stopPropagation();
      this.run();
    } else if (event.key === "F6") {
      event.preventDefault();
      const regions = editorRegions(root, this.codePane);
      const at = regionOf(regions, chunkRC3VAESC_cjs.modalActiveElement(this.ownerDocument));
      const step2 = event.shiftKey ? -1 : 1;
      focusRegion(regions[(at + step2 + regions.length) % regions.length]);
    } else if (roveEditor(root, event)) {
      return;
    } else if (this.modal && event.key === "Escape" && !event.defaultPrevented) {
      event.preventDefault();
      this.fire(VBA_EDITOR_EVENTS.close, {});
    } else if (this.modal && window) trapTab(event, window);
  }
  debugShortcut(_event) {
    return false;
  }
  onCodeChange(event) {
    event.stopPropagation();
    const pane = event.target;
    const detail = event.detail;
    this.fire(VBA_EDITOR_EVENTS.sourceChange, {
      module: pane.dataset.module ?? "",
      ...detail.history && { history: detail.history },
      get source() {
        return detail.source;
      }
    });
    if (`${pane.canUndo}${pane.canRedo}` !== this.history) this.requestUpdate();
  }
  selectTab(tab) {
    this.tab = tab;
    this.bottomOpen = true;
  }
};

// raw-css:src/vba/editor/project-tree.css?raw
var project_tree_default = ":host {\n	display: block;\n	min-height: 0;\n	overflow: auto;\n	background: var(--office-background);\n	color: var(--office-foreground);\n	font: var(--office-font-size) / 1.3 var(--office-font);\n}\n:host([hidden]) {\n	display: none !important;\n}\n[role='tree'] {\n	position: relative;\n	padding: var(--office-space-1) 0;\n}\n/* The Tab stop when it is scrolled out of the drawn rows: drawn in its place, out of the flow. */\n.away {\n	position: absolute;\n	inset-inline: 0;\n}\n.item {\n	outline: none;\n}\n.row {\n	display: flex;\n	align-items: center;\n	gap: var(--office-space-1);\n	min-height: var(--office-control-height);\n	padding-inline-end: var(--office-space-2);\n	white-space: nowrap;\n	cursor: default;\n	user-select: none;\n}\n.row:hover {\n	background: var(--office-surface);\n}\n.item[aria-selected='true'] {\n	background: var(--office-selected);\n	box-shadow: inset 3px 0 0 var(--office-accent);\n}\n.item:focus-visible {\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: calc(-1 * var(--office-focus-width));\n}\n.twisty {\n	display: inline-block;\n	width: 1em;\n	flex: none;\n	color: var(--office-muted-foreground);\n	text-align: center;\n}\n.glyph {\n	flex: none;\n	width: var(--office-icon-size-md);\n	height: var(--office-icon-size-md);\n	fill: none;\n	stroke: currentColor;\n	stroke-width: var(--office-icon-stroke);\n	stroke-linecap: round;\n	stroke-linejoin: round;\n}\n.locked {\n	margin-inline-start: var(--office-space-2);\n	color: var(--office-muted-foreground);\n	font-style: italic;\n}\n@media (pointer: coarse) {\n	.row {\n		min-height: var(--office-target-size-touch);\n	}\n}\n@media (forced-colors: active) {\n	.item[aria-selected='true'] {\n		forced-color-adjust: none;\n		background: Highlight;\n		color: HighlightText;\n		box-shadow: none;\n	}\n	.item:focus-visible {\n		outline-color: CanvasText;\n	}\n}\n";

// src/vba/editor/tree-rows.ts
var ROOT = "project";
function treeRows(project, collapsed) {
  if (!project) return [];
  const rows = [{ id: ROOT, parent: null, expandable: !project.locked }];
  if (project.locked || collapsed.has(ROOT)) return rows;
  const byKind = /* @__PURE__ */ new Map();
  for (const module of project.modules) {
    const list = byKind.get(module.kind);
    if (list) list.push(module);
    else byKind.set(module.kind, [module]);
  }
  for (const group of project.groups) {
    const modules = byKind.get(group.kind);
    if (!modules?.length) continue;
    const id = `group-${group.kind}`;
    rows.push({ id, parent: ROOT, expandable: true });
    if (collapsed.has(id)) continue;
    for (const module of modules)
      rows.push({ id: `module-${module.id}`, parent: id, expandable: false, module });
  }
  return rows;
}
function placeRows(rows) {
  const sizes = /* @__PURE__ */ new Map();
  for (const row of rows) sizes.set(row.parent, (sizes.get(row.parent) ?? 0) + 1);
  const seen = /* @__PURE__ */ new Map();
  return rows.map((row) => {
    const position = (seen.get(row.parent) ?? 0) + 1;
    seen.set(row.parent, position);
    const level = row.parent === null ? 1 : row.module ? 3 : 2;
    return { row, level, size: sizes.get(row.parent) ?? 1, position };
  });
}
var VIRTUAL_ROWS = 300;
var OVERSCAN2 = 30;
function treeWindow(scrollTop, height, rowHeight, count) {
  if (count <= VIRTUAL_ROWS) return { from: 0, to: count };
  const size = rowHeight > 0 ? rowHeight : 24;
  const first = Math.floor(Math.max(0, scrollTop) / size);
  const visible = Math.ceil((height > 0 ? height : 600) / size);
  return {
    from: Math.max(0, first - OVERSCAN2),
    to: Math.min(count, first + visible + OVERSCAN2)
  };
}

// src/vba/editor/project-tree.ts
var VBA_TREE_EVENTS = {
  select: "office-vba-module-select",
  open: "office-vba-module-open"
};
var ROW_HEIGHT = 24;
var OfficeUiVbaProjectTree = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static styles = chunkYKQC6SDC_cjs.controlStyles(project_tree_default);
  static properties = {
    project: { attribute: false },
    selected: { type: String },
    locale: { type: String },
    strings: { attribute: false },
    collapsed: { state: true },
    focusId: { state: true }
  };
  rowHeight = ROW_HEIGHT;
  drawn = { from: 0, to: 0 };
  constructor() {
    super();
    this.project = null;
    this.selected = "";
    this.locale = "";
    this.strings = null;
    this.collapsed = /* @__PURE__ */ new Set();
    this.focusId = "";
    this.addEventListener("scroll", () => this.onScroll());
  }
  rows() {
    return treeRows(this.project, this.collapsed);
  }
  toggle(id, open) {
    const next = new Set(this.collapsed);
    if (open) next.delete(id);
    else next.add(id);
    this.collapsed = next;
  }
  moveTo(row, rows) {
    if (!row) return;
    const index = rows.indexOf(row);
    const top = index * this.rowHeight;
    if (top < this.scrollTop) this.scrollTop = top;
    else if (top + this.rowHeight > this.scrollTop + this.clientHeight)
      this.scrollTop = top + this.rowHeight - this.clientHeight;
    this.focusId = row.id;
    this.requestUpdate();
    this.rowElement(row.id)?.focus();
    if (row.module && row.module.id !== this.selected) {
      this.selected = row.module.id;
      this.fire(VBA_TREE_EVENTS.select, { module: row.module.id });
    }
  }
  /** A drawn row by id (compared, not put in a selector: an id may hold any character). */
  rowElement(id) {
    return [...this.renderRoot.querySelectorAll("[data-row]")].find(
      (item) => item.dataset.row === id
    );
  }
  /** Enter or a double click: open a module's code, or open or close a folder. */
  activate(row, open) {
    if (row.module) this.fire(VBA_TREE_EVENTS.open, { module: row.module.id });
    else if (row.expandable) this.toggle(row.id, !open);
  }
  onKey(event) {
    const rows = this.rows();
    const current = this.current(rows);
    const at = Math.max(
      0,
      rows.findIndex((row2) => row2.id === current)
    );
    const row = rows[at];
    if (!row) return;
    const open = row.expandable && !this.collapsed.has(row.id);
    const page = Math.max(1, Math.floor(this.clientHeight / this.rowHeight) - 1);
    const moves = {
      ArrowDown: rows[at + 1],
      ArrowUp: rows[at - 1],
      PageDown: rows[Math.min(rows.length - 1, at + page)],
      PageUp: rows[Math.max(0, at - page)],
      Home: rows[0],
      End: rows.at(-1)
    };
    if (Object.hasOwn(moves, event.key)) this.moveTo(moves[event.key], rows);
    else if (event.key === "ArrowRight") {
      if (row.expandable && !open) this.toggle(row.id, true);
      else if (open) this.moveTo(rows[at + 1], rows);
    } else if (event.key === "ArrowLeft") {
      if (open) this.toggle(row.id, false);
      else
        this.moveTo(
          rows.find((item) => item.id === row.parent),
          rows
        );
    } else if (event.key === "Enter") this.activate(row, open);
    else return;
    event.preventDefault();
  }
  onScroll() {
    const count = this.rows().length;
    const wanted = treeWindow(this.scrollTop, this.clientHeight, this.rowHeight, count);
    if (wanted.from < this.drawn.from || wanted.to > this.drawn.to) this.requestUpdate();
  }
  /** The row that holds the Tab stop: the focused one, else the selected module, else the root. */
  current(rows) {
    if (rows.some((row) => row.id === this.focusId)) return this.focusId;
    const selected = `module-${this.selected}`;
    return rows.some((row) => row.id === selected) ? selected : ROOT;
  }
  label(row) {
    const project = this.project;
    if (row.module) return { text: row.module.name, icon: moduleGlyph(row.module.kind) };
    if (row.id === ROOT) {
      const text = project.document ? `${project.name} (${project.document})` : project.name;
      return { text, icon: vbaGlyph("project") };
    }
    const kind = row.id.slice("group-".length);
    const group = project.groups.find((item) => item.kind === kind);
    return { text: group?.label ?? kind, icon: vbaGlyph("folder") };
  }
  updated(changed) {
    if (changed.has("selected") && this.selected) {
      const index = this.rows().findIndex((row) => row.module?.id === this.selected);
      const top = index * this.rowHeight;
      if (index >= 0 && (top < this.scrollTop || top + this.rowHeight > this.scrollTop + this.clientHeight))
        this.scrollTop = Math.max(0, top - Math.floor(this.clientHeight / 3));
    }
    const first = this.renderRoot.querySelector('[role="treeitem"]');
    const height = first?.getBoundingClientRect().height ?? 0;
    if (height > 0 && Math.abs(height - this.rowHeight) > 0.5) {
      this.rowHeight = height;
      this.requestUpdate();
    }
  }
  render() {
    const t = vbaTranslator(vbaUiStrings(this.locale, this.strings));
    const rows = this.rows();
    const tabStop = this.current(rows);
    const placed = placeRows(rows);
    const focusIndex = rows.findIndex((row) => row.id === tabStop);
    const { from, to } = treeWindow(this.scrollTop, this.clientHeight, this.rowHeight, rows.length);
    this.drawn = { from, to };
    const above = from * this.rowHeight;
    const below = (rows.length - to) * this.rowHeight;
    const shown = placed.slice(from, to);
    const away = focusIndex >= 0 && (focusIndex < from || focusIndex >= to) ? placed[focusIndex] : null;
    if (away) shown.push(away);
    return lit.html`<div
			role="tree"
			aria-label=${t("projectTree")}
			style=${`padding-block: calc(${above}px + var(--office-space-1)) calc(${below}px + var(--office-space-1))`}
			@keydown=${this.onKey}
			>${shown.map(({ row, level, size, position }) => {
      const open = row.expandable && !this.collapsed.has(row.id);
      const { text, icon } = this.label(row);
      return lit.html`<div
					role="treeitem"
					data-row=${row.id}
					aria-level=${level}
					aria-setsize=${size}
					aria-posinset=${position}
					aria-expanded=${row.expandable ? String(open) : lit.nothing}
					aria-selected=${row.module ? String(row.module.id === this.selected) : lit.nothing}
					tabindex=${row.id === tabStop ? "0" : "-1"}
					class=${row === away?.row ? "item row away" : "item row"}
					style=${`padding-inline-start: calc(${level - 1} * 1.25rem + 0.25rem)${row === away?.row ? `; top: calc(${focusIndex * this.rowHeight}px + var(--office-space-1))` : ""}`}
					@focus=${() => this.focusId = row.id}
					@click=${() => this.moveTo(row, rows)}
					@dblclick=${() => this.activate(row, open)}
					><span
						class="twisty"
						aria-hidden="true"
						@click=${(event) => {
        if (!row.expandable) return;
        event.stopPropagation();
        this.toggle(row.id, !open);
        this.moveTo(row, this.rows());
      }}
						>${row.expandable ? open ? "\u25BE" : "\u25B8" : ""}</span
					>${icon}<span class="label">${text}</span>${row.id === ROOT && this.project?.locked ? lit.html`<span class="locked">${t("lockedTitle")}</span>` : lit.nothing}</div
				>`;
    })}</div
		>`;
  }
};
var defineVbaProjectTree = chunkTZF262D7_cjs.definer(
  "office-ui-vba-project-tree",
  () => OfficeUiVbaProjectTree
);

// src/vba/editor/vba-editor.ts
var OfficeUiVbaEditor = class extends VbaEditorBase {
  debug = new EditorDebugger((frame) => {
    if (frame) {
      this.selectTab(this.tab === "watches" ? "watches" : "locals");
      const id = this.modules.find((m) => m.name.toLowerCase() === frame.module.toLowerCase())?.id;
      if (id) {
        this.openModule(id);
        void this.updateComplete.then(async () => {
          const pane = this.codePane;
          await pane?.updateComplete;
          if (this.isConnected && this.active === id && this.debug.current === frame)
            pane?.reveal(frame.line, frame.column);
        });
      }
    }
    this.requestUpdate();
  });
  get debuggerEnabled() {
    return !!this.project?.canDebug && !this.project.locked;
  }
  willUpdate(changed) {
    super.willUpdate(changed);
    if (!changed.has("project")) return;
    if (!this.debuggerEnabled) {
      this.debug.reset();
      if (this.tab !== "errors") this.tab = "immediate";
      return;
    }
    if (this.debug.breakpoints.length) {
      for (const previous of changed.get("project")?.modules ?? []) {
        const current = this.module(previous.id);
        if (previous.name !== current?.name || previous.source !== current.source)
          this.debug.clearBreakpoints(previous.name);
      }
    }
  }
  disconnectedCallback() {
    this.debug.end();
    super.disconnectedCallback();
  }
  run() {
    if (this.debug.snapshot) this.debug.resume("continue");
    else super.run();
  }
  debugAction(action) {
    if (!this.debuggerEnabled) return;
    if (action === "pause") {
      if (this.debug.running && !this.debug.snapshot) this.fire(VBA_EDITOR_EVENTS.pause, {});
    } else if (action === "toggle" || action === "condition" || action === "clear") {
      if (this.running) return;
      const module = this.module(this.active);
      if (action === "clear") this.debug.clearBreakpoints();
      else if (module && this.codePane) {
        const { line } = this.codePane.caret;
        if (action === "toggle") this.debug.toggle(module.name, line);
        else this.editCondition(module.name, line);
      }
    } else if (this.debug.snapshot) this.debug.resume(action);
    else if (action === "stepInto" && !this.running && this.active)
      this.fire(VBA_EDITOR_EVENTS.stepInto, {
        module: this.active,
        procedure: this.codePane?.currentProcedure?.name ?? null
      });
  }
  /** Opens the condition of a line's breakpoint, setting the breakpoint when there is none. */
  editCondition(module, line) {
    const set = () => this.debug.breakpoints.some((p) => p.module === module && p.line === line);
    if (!set()) this.debug.toggle(module, line);
    if (!set()) return;
    this.selectTab("breakpoints");
    void this.updateComplete.then(
      () => this.renderRoot.querySelector(`[data-point="${CSS.escape(`${module}:${line}`)}"]`)?.focus()
    );
  }
  /** A paused macro holds the session, so the host could only answer after it ends. */
  async printPaused(text) {
    const error = await this.debug.print(text).catch(() => void 0);
    if (error) this.appendImmediate(evaluationMessage(error, this.t));
  }
  debugShortcut(event) {
    const action = debugKey(event);
    if (!action || !this.debuggerEnabled) return false;
    event.preventDefault();
    event.stopPropagation();
    if (!event.repeat) this.debugAction(action);
    return true;
  }
  render() {
    const t = this.t;
    const project = this.project;
    const locked = !!project?.locked;
    const editable = this.editable && !this.running;
    const debug = this.debuggerEnabled ? this.debug : null;
    const selected = this.module(this.selected);
    const pane = this.codePane;
    const problems = this.modules.flatMap(
      (module) => (module.diagnostics ?? []).map((item) => ({ ...item, module }))
    );
    const toolbar = renderToolbar(
      {
        editable,
        running: this.running,
        canUndo: !!pane?.canUndo,
        canRedo: !!pane?.canRedo,
        hasCode: !!this.module(this.active),
        module: selected,
        explorerOpen: this.explorerOpen,
        debug
      },
      t,
      {
        insert: (kind) => this.fire(VBA_EDITOR_EVENTS.insert, { kind }),
        remove: () => void this.confirmRemove(),
        undo: () => {
          pane?.undo();
          this.requestUpdate();
        },
        redo: () => {
          pane?.redo();
          this.requestUpdate();
        },
        find: (replace) => pane?.openFind(replace),
        run: () => this.run(),
        debugAction: (action) => this.debugAction(action),
        reset: () => this.fire(VBA_EDITOR_EVENTS.reset, {}),
        toggleExplorer: () => this.explorerOpen = !this.explorerOpen
      }
    );
    const side = renderSide(
      {
        project,
        selected: this.selected,
        module: selected,
        open: this.explorerOpen,
        locale: this.locale,
        strings: this.strings,
        draft: this.nameDraft,
        error: this.nameError,
        editable
      },
      t,
      {
        select: (module) => this.selected = module,
        open: (module) => this.openModule(module),
        input: (name) => {
          this.nameDraft = name;
          this.nameError = "";
        },
        commit: () => this.commitName(),
        revert: () => {
          this.nameDraft = null;
          this.nameError = "";
        }
      }
    );
    const bottom = renderBottom(
      {
        tab: this.tab,
        debug,
        open: this.bottomOpen,
        problems,
        immediateReason: this.immediateDisabledReason
      },
      t,
      {
        select: (tab) => this.selectTab(tab),
        toggle: () => this.bottomOpen = !this.bottomOpen,
        clear: () => this.clearImmediate(),
        open: (problem) => this.openModule(problem.module.id, problem.line, problem.column),
        openLine: (name, line) => {
          const id = this.modules.find((m) => m.name === name)?.id;
          if (id) this.openModule(id, line);
        },
        immediateKey: (event) => this.immediateLog.onKey(event, (text) => {
          if (this.debug.snapshot) void this.printPaused(text);
          else this.fire(VBA_EDITOR_EVENTS.immediate, { text });
        })
      }
    );
    return renderEditorView({
      t,
      modal: this.modal,
      title: project ? t("editorTitleProject", { project: project.name }) : t("editorTitle"),
      toolbar,
      banner: project?.readOnly && !locked ? project.readOnlyReason ?? t("readOnly") : this.note,
      side,
      explorerOpen: this.explorerOpen,
      sideWidth: this.sideWidth,
      bottomHeight: this.bottomHeight,
      bottomOpen: this.bottomOpen,
      panes: renderPanes({
        t,
        locked,
        debug,
        running: this.running,
        active: this.active,
        modules: this.opened.map((id) => this.module(id)).filter((m) => !!m),
        editable,
        locale: this.locale,
        strings: this.strings,
        highlighter: this.highlighter
      }),
      bottom,
      close: () => this.fire(VBA_EDITOR_EVENTS.close, {}),
      resizeSide: (value) => this.sideWidth = value,
      resizeBottom: (value) => this.bottomHeight = value,
      codeChange: (event) => this.onCodeChange(event)
    });
  }
};
var defineVbaEditor = chunkTZF262D7_cjs.definer("office-ui-vba-editor", () => OfficeUiVbaEditor, [
  defineVbaProjectTree,
  defineVbaCodePane
]);

// src/vba/inputbox.ts
var OfficeUiVbaInputBox = class extends chunkJRDBDVHA_cjs.OfficeUiMessageDialog {
  static resultEvent = "office-vba-inputbox-result";
  static properties = {
    ...chunkJRDBDVHA_cjs.OfficeUiMessageDialog.properties,
    locale: { type: String },
    strings: { attribute: false }
  };
  constructor() {
    super();
    this.kind = "prompt";
    this.locale = "";
    this.strings = null;
  }
  /** OK comes before Cancel, as in VBA's InputBox. */
  get confirmFirst() {
    return true;
  }
  willUpdate(changed) {
    super.willUpdate(changed);
    const strings = vbaUiStrings(this.locale, this.strings);
    this.confirmLabel = strings.ok;
    this.cancelLabel = strings.cancel;
    if (!this.heading) this.heading = strings.defaultTitle;
  }
};
var defineVbaInputBox = chunkTZF262D7_cjs.definer("office-ui-vba-inputbox", () => OfficeUiVbaInputBox);
function button(label, id, state, press, className = "") {
  const reason = state.reason ? `${id}-reason` : void 0;
  return lit.html`<button
			type="button"
			class=${className || lit.nothing}
			data-command=${id}
			?disabled=${!state.enabled && !reason}
			aria-disabled=${!state.enabled && reason ? "true" : lit.nothing}
			aria-describedby=${reason ?? lit.nothing}
			title=${state.reason ?? lit.nothing}
			@click=${press}
			>${label}</button
		>${reason ? lit.html`<span id=${reason} class="sr-only">${state.reason}</span>` : lit.nothing}`;
}
function renderMacrosCommands(commands, withOptions, t, press) {
  const act = (command, state) => () => {
    if (state.enabled) press(command);
  };
  return lit.html`<div class="commands"
		>${button(t("run"), "run", commands.run, act("run", commands.run))}${button(
    t("stepInto"),
    "step-into",
    commands.stepInto,
    act("stepInto", commands.stepInto)
  )}${button(t("edit"), "edit", commands.edit, act("edit", commands.edit))}${button(
    t("create"),
    "create",
    commands.create,
    act("create", commands.create)
  )}${button(t("delete"), "delete", commands.delete, act("delete", commands.delete))}${withOptions ? button(t("options"), "options", commands.options, act("options", commands.options)) : lit.nothing}${button(t("cancel"), "cancel", { enabled: true }, () => press("cancel"), "cancel")}</div
	>`;
}
function renderMacroList(shown, all, match, active, t, on2) {
  if (!shown.length) return lit.html`<p class="empty">${t("noMacros")}</p>`;
  return lit.html`${shown.map(
    (macro, index) => lit.html`<div
				id=${`macro-${index}`}
				role="option"
				class="option"
				aria-selected=${macro === match || !match && index === active ? "true" : "false"}
				?data-active=${index === active}
				@click=${() => on2.pick(macro, index)}
				@dblclick=${() => {
      on2.pick(macro, index);
      on2.run();
    }}
				>${macroLabel(macro, all)}</div
			>`
  )}`;
}
function shortcutPrefix(key, t) {
  return key && key !== key.toLocaleLowerCase() ? t("shortcutCtrlShift") : t("shortcutCtrl");
}
function renderMacroOptions(draft, t, actions) {
  return lit.html`<office-ui-dialog
		?open=${draft !== null}
		class="options-dialog"
		heading=${t("optionsTitle")}
		close-label=${t("close")}
		@office-dialog-close=${(event) => {
    if (event.target !== event.currentTarget) return;
    event.preventDefault();
    actions.cancel();
  }}
		>${draft ? optionsBody(draft, t, actions) : lit.nothing}</office-ui-dialog
	>`;
}
function optionsBody(draft, t, actions) {
  const submit = () => {
    if (!isVbaShortcut(draft.shortcut))
      return actions.change({ ...draft, error: t("invalidShortcut") });
    actions.save(draft);
  };
  return lit.html`<div class="options"
			><p class="options-macro">${t("optionsMacro", { name: draft.macro.name })}</p>${actions.hasShortcuts === false ? lit.nothing : lit.html`<label for="shortcut">${t("shortcutKey")}</label
							><div class="shortcut"
								><span id="shortcut-prefix">${shortcutPrefix(draft.shortcut, t)}</span
								><input
									id="shortcut"
									type="text"
									maxlength="1"
									autocomplete="off"
									spellcheck="false"
									aria-describedby=${draft.error ? "shortcut-prefix shortcut-hint shortcut-error" : "shortcut-prefix shortcut-hint"}
									aria-invalid=${draft.error ? "true" : "false"}
									.value=${live_js.live(draft.shortcut)}
									@input=${(event) => actions.change({
    ...draft,
    shortcut: event.target.value,
    error: ""
  })}
									@keydown=${(event) => {
    if (event.key === "Enter" && !event.isComposing) {
      event.preventDefault();
      submit();
    }
  }} /></div
							><p id="shortcut-hint" class="hint">${t("shortcutHint")}</p>${draft.error ? lit.html`<p id="shortcut-error" class="error" role="alert">${draft.error}</p>` : lit.nothing}`}<label for="options-description">${t("description")}</label
			><input
				id="options-description"
				type="text"
				@keydown=${(event) => {
    if (event.key === "Enter" && !event.isComposing) {
      event.preventDefault();
      submit();
    }
  }}
				.value=${live_js.live(draft.description)}
				@input=${(event) => actions.change({
    ...draft,
    description: event.target.value
  })} /></div
		><button slot="footer" type="button" class="primary" data-command="options-ok" @click=${submit}
			>${t("ok")}</button
		><button
			slot="footer"
			type="button"
			data-command="options-cancel"
			@click=${() => actions.cancel()}
			>${t("cancel")}</button
		>`;
}

// raw-css:src/vba/macros-dialog.css?raw
var macros_dialog_default = ":host {\n	display: contents;\n}\noffice-ui-dialog {\n	/* A dark page leaves the shared scrim too faint: darken it there. */\n	--office-overlay: light-dark(rgb(0 0 0 / 40%), rgb(0 0 0 / 65%));\n}\noffice-ui-dialog::part(box) {\n	width: min(34rem, calc(100vw - 2 * var(--office-space-4)));\n	border-color: light-dark(\n		var(--office-border),\n		color-mix(in srgb, var(--office-foreground) 35%, var(--office-background))\n	);\n	box-shadow: var(--office-shadow-lg);\n}\noffice-ui-dialog.options-dialog::part(box) {\n	width: min(24rem, calc(100vw - 2 * var(--office-space-4)));\n}\n.layout {\n	display: flex;\n	gap: var(--office-space-4);\n	align-items: stretch;\n}\n.main {\n	display: flex;\n	flex: 1 1 auto;\n	flex-direction: column;\n	gap: var(--office-space-1);\n	min-width: 0;\n}\n.main label {\n	margin-top: var(--office-space-2);\n}\n.main label:first-child {\n	margin-top: 0;\n}\ninput,\nselect {\n	box-sizing: border-box;\n	width: 100%;\n	min-height: var(--office-control-height-lg);\n	padding: var(--office-space-1) var(--office-space-2);\n	border: var(--office-border-width) solid var(--office-control-border);\n	border-radius: var(--office-radius-md);\n	background: var(--office-background);\n	color: var(--office-foreground);\n	font: inherit;\n}\ninput:focus-visible,\nselect:focus-visible,\nbutton:focus-visible {\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: var(--office-focus-offset);\n}\n.list {\n	box-sizing: border-box;\n	height: 11rem;\n	overflow: auto;\n	border: var(--office-border-width) solid var(--office-control-border);\n	border-radius: var(--office-radius-md);\n	background: var(--office-background);\n}\n.option {\n	padding: var(--office-space-1) var(--office-space-2);\n	cursor: default;\n	white-space: nowrap;\n	overflow: hidden;\n	text-overflow: ellipsis;\n}\n.option:hover {\n	background: var(--office-surface);\n}\n.option[aria-selected='true'] {\n	background: var(--office-selected);\n	box-shadow: inset 3px 0 0 var(--office-accent);\n}\n.option[data-active] {\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: calc(-1 * var(--office-focus-width));\n}\n.empty {\n	margin: 0;\n	padding: var(--office-space-2);\n	color: var(--office-muted-foreground);\n}\n.description {\n	margin-top: var(--office-space-2);\n}\n.description p {\n	min-height: 2.8em;\n	margin: var(--office-space-1) 0 0;\n	padding: var(--office-space-1) var(--office-space-2);\n	border: var(--office-border-width) solid var(--office-border);\n	border-radius: var(--office-radius-md);\n	background: var(--office-surface);\n	white-space: pre-wrap;\n	overflow-wrap: anywhere;\n}\n.notice {\n	margin: var(--office-space-2) 0 0;\n	padding: var(--office-space-1-5) var(--office-space-2);\n	border-radius: var(--office-radius-md);\n	background: var(--office-notice-background);\n	color: var(--office-notice-foreground);\n}\n.commands {\n	display: flex;\n	flex: none;\n	flex-direction: column;\n	gap: var(--office-space-2);\n	width: 8rem;\n}\nbutton {\n	box-sizing: border-box;\n	min-height: var(--office-control-height-lg);\n	padding: var(--office-space-1) var(--office-space-3);\n	border: var(--office-border-width) solid var(--office-border);\n	border-radius: var(--office-radius-md);\n	background: var(--office-surface);\n	color: var(--office-foreground);\n	font: 500 var(--office-font-size) / 1.2 var(--office-font);\n	cursor: pointer;\n	touch-action: manipulation;\n}\nbutton:hover:not(:disabled, [aria-disabled='true']) {\n	background: var(--office-selected);\n}\n/* Unavailable commands stay readable (a reason is announced for most): softer, not faint. */\nbutton:disabled,\nbutton[aria-disabled='true'] {\n	border-style: dashed;\n	background: transparent;\n	color: color-mix(in srgb, var(--office-foreground) 72%, var(--office-background));\n	cursor: not-allowed;\n}\nbutton.primary {\n	border-color: var(--office-accent);\n	background: var(--office-accent);\n	color: var(--office-accent-foreground);\n}\n.commands .cancel {\n	margin-top: auto;\n}\n.options {\n	display: flex;\n	flex-direction: column;\n	gap: var(--office-space-1);\n}\n.options-macro {\n	margin: 0 0 var(--office-space-2);\n	overflow-wrap: anywhere;\n}\n.shortcut {\n	display: flex;\n	align-items: center;\n	gap: var(--office-space-2);\n}\n.shortcut input {\n	width: 3rem;\n	text-align: center;\n}\n.hint {\n	margin: 0 0 var(--office-space-2);\n	color: var(--office-muted-foreground);\n	font-size: var(--office-font-size-sm);\n}\n.error {\n	margin: 0 0 var(--office-space-2);\n	color: var(--office-danger);\n}\n.sr-only {\n	position: absolute;\n	width: 1px;\n	height: 1px;\n	overflow: hidden;\n	clip-path: inset(50%);\n	white-space: nowrap;\n}\n@media (max-width: 30rem) {\n	.layout {\n		flex-direction: column;\n	}\n	.commands {\n		flex-direction: row;\n		flex-wrap: wrap;\n		width: auto;\n	}\n	.commands button {\n		flex: 1 1 6rem;\n	}\n	.commands .cancel {\n		margin-top: 0;\n	}\n}\n@media (pointer: coarse) {\n	button,\n	input,\n	select {\n		min-height: var(--office-target-size-touch);\n	}\n	input,\n	select {\n		font-size: var(--office-font-size-touch);\n	}\n	.option {\n		padding-block: var(--office-space-2);\n	}\n}\n@media (forced-colors: active) {\n	.option[aria-selected='true'] {\n		forced-color-adjust: none;\n		background: Highlight;\n		color: HighlightText;\n		box-shadow: none;\n	}\n	.option[data-active] {\n		outline-color: CanvasText;\n	}\n	button:disabled,\n	button[aria-disabled='true'] {\n		color: GrayText;\n		border-color: GrayText;\n	}\n	button.primary {\n		border-color: ButtonText;\n		background: ButtonFace;\n		color: ButtonText;\n	}\n	.notice,\n	.description p {\n		border: 1px solid CanvasText;\n		background: Canvas;\n		color: CanvasText;\n	}\n}\n";

// src/vba/macros-dialog.ts
var VBA_MACROS_EVENTS = {
  run: "office-vba-macro-run",
  stepInto: "office-vba-macro-step-into",
  edit: "office-vba-macro-edit",
  create: "office-vba-macro-create",
  delete: "office-vba-macro-delete",
  optionsChange: "office-vba-macro-options-change",
  scopeChange: "office-vba-macro-scope-change",
  close: "office-vba-macros-close"
};
var EMPTY = { macros: [], scopes: [], canRun: false, canEdit: false };
var OfficeUiVbaMacrosDialog = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static styles = chunkYKQC6SDC_cjs.controlStyles(macros_dialog_default);
  static properties = {
    open: chunkYKQC6SDC_cjs.flag,
    model: { attribute: false },
    locale: { type: String },
    strings: { attribute: false },
    typed: { state: true },
    query: { state: true },
    active: { state: true },
    picked: { state: true },
    draft: { state: true }
  };
  /** The first Down after typing takes the selected first match rather than the one after it. */
  soft = false;
  constructor() {
    super();
    this.open = false;
    this.model = EMPTY;
    this.locale = "";
    this.strings = null;
    this.typed = "";
    this.query = "";
    this.active = -1;
    this.picked = null;
    this.draft = null;
  }
  get t() {
    return vbaTranslator(vbaUiStrings(this.locale, this.strings));
  }
  get scope() {
    return this.model.scope ?? this.model.scopes[0]?.id ?? "";
  }
  get sorted() {
    return sortMacros(this.model.macros);
  }
  get named() {
    return matchMacro(this.model.macros, this.typed, this.picked);
  }
  detail(macro) {
    return { macro, name: this.typed.trim(), scope: this.scope };
  }
  willUpdate(changed) {
    const opened = changed.has("open") && this.open;
    if (opened || changed.has("model") && !this.typed) {
      const first = this.model.selected ?? this.sorted[0]?.name ?? "";
      this.picked = matchMacro(this.model.macros, first);
      this.typed = this.picked ? macroLabel(this.picked, this.model.macros) : first;
      this.query = "";
      this.active = -1;
      this.draft = null;
    }
    if (changed.has("model") && this.picked && !this.model.macros.includes(this.picked))
      this.picked = null;
  }
  /** Focus the first field when the dialog or its Options dialog opens; keep the pick in view. */
  updated(changed) {
    const field = changed.has("draft") && this.draft && !changed.get("draft") ? this.model.hasShortcuts === false ? "#options-description" : "#shortcut" : changed.has("open") && this.open ? "#name" : "";
    if (field) this.renderRoot.querySelector(field)?.focus();
    if (changed.has("active") || changed.has("open"))
      this.renderRoot.querySelector(
        this.active >= 0 ? `#macro-${this.active}` : '.option[aria-selected="true"]'
      )?.scrollIntoView?.({ block: "nearest" });
  }
  /** Restore the dialog's initial focus after its trust bar closes. */
  focusName() {
    this.renderRoot.querySelector("#name")?.focus();
  }
  close() {
    this.open = false;
    this.draft = null;
    this.fire(VBA_MACROS_EVENTS.close, this.detail(null));
  }
  async command(name) {
    const macro = this.named;
    if (name === "cancel") return this.close();
    if (name === "options") {
      if (macro)
        this.draft = {
          macro,
          shortcut: macro.shortcut ?? "",
          description: macro.description ?? "",
          error: ""
        };
      return;
    }
    if (name === "delete") {
      if (!macro) return;
      const sure = await chunkJRDBDVHA_cjs.confirmDialog({
        title: this.t("deleteTitle"),
        message: this.t("deleteMessage", { name: macroLabel(macro, this.model.macros) }),
        confirmLabel: this.t("yes"),
        cancelLabel: this.t("no"),
        tone: "danger",
        host: this.renderRoot.querySelector("office-ui-dialog")
      });
      if (sure) this.fire(VBA_MACROS_EVENTS.delete, this.detail(macro));
      return;
    }
    this.fire(VBA_MACROS_EVENTS[name], this.detail(name === "create" ? null : macro));
    this.open = false;
  }
  pick(macro, index) {
    this.picked = macro;
    this.typed = macroLabel(macro, this.model.macros);
    this.active = index;
    this.soft = false;
  }
  onInput(value, shown) {
    this.typed = value;
    this.query = value;
    this.picked = null;
    this.active = value.trim() && shown(value).length ? 0 : -1;
    this.soft = this.active === 0;
  }
  onNameKey(event, shown) {
    if (event.key === "ArrowDown" || event.key === "ArrowUp") {
      event.preventDefault();
      if (!shown.length) return;
      const step2 = event.key === "ArrowDown" ? this.soft ? 0 : 1 : -1;
      const next = Math.min(shown.length - 1, Math.max(0, this.active + step2));
      this.pick(shown[next], next);
    } else if (event.key === "Enter" && !event.isComposing) {
      event.preventDefault();
      if (macrosCommands(this.model, this.typed, this.t, this.picked).run.enabled)
        void this.command("run");
    }
  }
  saveOptions(draft) {
    if (draft.shortcut && draft.shortcut !== draft.macro.shortcut && this.model.macros.some((entry) => entry.shortcut === draft.shortcut)) {
      this.draft = { ...draft, error: this.t("shortcutInUse") };
      return;
    }
    this.draft = null;
    this.fire(VBA_MACROS_EVENTS.optionsChange, {
      ...this.detail(draft.macro),
      shortcut: draft.shortcut,
      description: draft.description
    });
  }
  render() {
    const t = this.t;
    const model = this.model;
    const sorted = this.sorted;
    const shown = filterMacros(sorted, this.query);
    const match = this.named;
    const commands = macrosCommands(model, this.typed, t, this.picked);
    const activeId = this.active >= 0 && this.active < shown.length ? `macro-${this.active}` : "";
    const notice = !model.canRun ? model.disabledReason ?? t("macrosDisabled") : "";
    return lit.html`<office-ui-dialog
				?open=${this.open}
				heading=${t("macrosTitle")}
				close-label=${t("close")}
				@office-dialog-close=${(event) => {
      if (event.target !== event.currentTarget) return;
      event.preventDefault();
      this.close();
    }}
				><div class="layout"
					><div class="main"
						><label for="name">${t("macroName")}</label
						><input
							id="name"
							type="text"
							role="combobox"
							autocomplete="off"
							spellcheck="false"
							aria-autocomplete="list"
							aria-expanded="true"
							aria-controls="list"
							aria-activedescendant=${activeId || lit.nothing}
							.value=${live_js.live(this.typed)}
							@input=${(event) => this.onInput(
      event.target.value,
      (typed) => filterMacros(sorted, typed)
    )}
							@keydown=${(event) => this.onNameKey(event, shown)}
						/><div id="list" class="list" role="listbox" aria-label=${t("macroList")}
							>${renderMacroList(shown, model.macros, match, this.active, t, {
      pick: (macro, index) => this.pick(macro, index),
      run: () => model.canRun && void this.command("run")
    })}</div
						><label for="scope">${t("macrosIn")}</label
						><select
							id="scope"
							.value=${live_js.live(this.scope)}
							@change=${(event) => this.fire(VBA_MACROS_EVENTS.scopeChange, {
      ...this.detail(null),
      scope: event.target.value
    })}
							>${model.scopes.map(
      (scope) => lit.html`<option value=${scope.id} ?selected=${scope.id === this.scope}
										>${scope.label}</option
									>`
    )}</select
						><div class="description" role="group" aria-labelledby="description-label"
							><span id="description-label">${t("description")}</span
							><p>${match?.description || (match ? t("noDescription") : "")}</p></div
						><slot name="macro-trust"
							>${notice ? lit.html`<p class="notice" role="note">${notice}</p>` : lit.nothing}</slot
						></div
					>${renderMacrosCommands(commands, model.hasOptions !== false, t, (command) => void this.command(command))}</div
				></office-ui-dialog
			>${renderMacroOptions(this.draft, t, {
      hasShortcuts: model.hasShortcuts !== false,
      change: (draft) => this.draft = draft,
      save: (draft) => this.saveOptions(draft),
      cancel: () => this.draft = null
    })}`;
  }
};
var defineVbaMacrosDialog = chunkTZF262D7_cjs.definer(
  "office-ui-vba-macros-dialog",
  () => OfficeUiVbaMacrosDialog,
  [chunkRJOR6XNG_cjs.defineDialog]
);

// raw-css:src/vba/msgbox.css?raw
var msgbox_default = "/* VBA MsgBox on top of the message dialog's sheet: icon beside the prompt, buttons in a row. */\n.message-row {\n	display: flex;\n	align-items: flex-start;\n	gap: var(--office-space-3);\n}\n.message-row.end {\n	justify-content: flex-end;\n	text-align: end;\n}\n.message-row .message {\n	flex: 1 1 auto;\n	min-width: 0;\n	max-height: 50vh;\n}\n.msgbox-icon {\n	flex: none;\n	width: 32px;\n	height: 32px;\n}\n.msgbox-icon .disc {\n	stroke: none;\n}\n.msgbox-icon .mark {\n	fill: none;\n	stroke-width: 3;\n	stroke-linecap: round;\n	stroke-linejoin: round;\n}\n.icon-critical .disc {\n	fill: var(--office-danger);\n}\n.icon-critical .mark {\n	stroke: var(--office-danger-foreground);\n}\n.icon-question .disc,\n.icon-information .disc {\n	fill: var(--office-accent);\n}\n.icon-question .mark,\n.icon-information .mark {\n	stroke: var(--office-accent-foreground);\n}\n.icon-question .dot,\n.icon-information .dot {\n	fill: var(--office-accent-foreground);\n}\n.icon-exclamation .disc {\n	fill: var(--office-warning);\n}\n.icon-exclamation .mark {\n	stroke: var(--office-foreground);\n}\n.icon-exclamation .dot {\n	fill: var(--office-foreground);\n}\n.actions {\n	justify-content: flex-end;\n}\n/* The default button is outlined, as the Windows message box draws it, not filled. */\nbutton.default {\n	border-color: var(--office-accent);\n	box-shadow: inset 0 0 0 1px var(--office-accent);\n}\n@media (forced-colors: active) {\n	button.default {\n		border-color: Highlight;\n		box-shadow: inset 0 0 0 1px Highlight;\n	}\n	.msgbox-icon .disc {\n		fill: Canvas;\n		stroke: CanvasText;\n		stroke-width: 1.5;\n	}\n	.msgbox-icon .mark {\n		stroke: CanvasText;\n	}\n	.msgbox-icon .dot {\n		fill: CanvasText;\n	}\n}\n";

// src/vba/msgbox-style.ts
var VbMsgBoxStyle = {
  vbMsgBoxHelpButton: 16384,
  vbMsgBoxRight: 524288,
  vbMsgBoxRtlReading: 1048576
};
var VbMsgBoxResult = {
  vbOK: 1,
  vbCancel: 2,
  vbAbort: 3,
  vbRetry: 4,
  vbIgnore: 5,
  vbYes: 6,
  vbNo: 7
};
var { vbOK, vbCancel, vbAbort, vbRetry, vbIgnore, vbYes, vbNo } = VbMsgBoxResult;
var ok = { label: "ok", result: vbOK };
var cancel = { label: "cancel", result: vbCancel };
var yes = { label: "yes", result: vbYes };
var no = { label: "no", result: vbNo };
var retry = { label: "retry", result: vbRetry };
var SETS = [
  [ok],
  [ok, cancel],
  [{ label: "abort", result: vbAbort }, retry, { label: "ignore", result: vbIgnore }],
  [yes, no, cancel],
  [yes, no],
  [retry, cancel]
];
var ICONS = [
  null,
  "critical",
  "question",
  "exclamation",
  "information"
];
function vbaMsgBoxLayout(style = 0) {
  const bits = Number.isFinite(style) ? Math.trunc(style) >>> 0 : 0;
  const buttons = SETS[bits & 15] ?? SETS[0];
  const icon = ICONS[bits >> 4 & 15] ?? null;
  const wanted = bits >> 8 & 15;
  const defaultIndex = wanted < buttons.length ? wanted : 0;
  const cancels = buttons.find((button2) => button2.result === vbCancel);
  const escapeResult = cancels ? vbCancel : buttons.length === 1 ? vbOK : null;
  return {
    buttons,
    icon,
    defaultIndex,
    escapeResult,
    alignEnd: (bits & VbMsgBoxStyle.vbMsgBoxRight) !== 0,
    rtl: (bits & VbMsgBoxStyle.vbMsgBoxRtlReading) !== 0,
    helpRequested: (bits & VbMsgBoxStyle.vbMsgBoxHelpButton) !== 0
  };
}

// src/vba/msgbox.ts
var ICON_LABEL = {
  critical: "iconCritical",
  question: "iconQuestion",
  exclamation: "iconExclamation",
  information: "iconInformation"
};
var OfficeUiVbaMsgBox = class extends chunkJRDBDVHA_cjs.OfficeUiMessageDialog {
  static resultEvent = "office-vba-msgbox-result";
  // The message dialog's sheets, then this one's (the shared basics are already among them).
  static styles = [...chunkJRDBDVHA_cjs.OfficeUiMessageDialog.styles, ...chunkYKQC6SDC_cjs.controlStyles(msgbox_default).slice(1)];
  static properties = {
    ...chunkJRDBDVHA_cjs.OfficeUiMessageDialog.properties,
    buttons: { type: Number },
    locale: { type: String },
    strings: { attribute: false }
  };
  answer = 0;
  constructor() {
    super();
    this.kind = "alert";
    this.buttons = 0;
    this.locale = "";
    this.strings = null;
  }
  get layout() {
    return vbaMsgBoxLayout(this.buttons);
  }
  /** Answer with `result`, the value of one of the box's buttons. */
  choose(result) {
    if (!this.layout.buttons.some((button2) => button2.result === result)) return;
    this.answer = result;
    this.finish(true);
  }
  resultDetail(confirmed) {
    return { confirmed, value: String(this.answer), button: this.answer };
  }
  dismiss(reason) {
    const escape = this.layout.escapeResult;
    if (reason === "escape" && escape !== null) this.choose(escape);
  }
  accept() {
    const { buttons, defaultIndex } = this.layout;
    const button2 = buttons[defaultIndex];
    if (button2) this.choose(button2.result);
  }
  initialFocus() {
    return this.renderRoot.querySelector("button[data-default]");
  }
  renderContent(title, body) {
    const t = vbaTranslator(vbaUiStrings(this.locale, this.strings));
    const layout = this.layout;
    const heading = this.heading || t("defaultTitle");
    return lit.html`<h2 id=${title}>${heading}</h2>
			<div
				id=${body}
				class=${layout.alignEnd ? "message-row end" : "message-row"}
				dir=${layout.rtl ? "rtl" : "auto"}
				>${layout.icon ? msgBoxIcon(layout.icon, t(ICON_LABEL[layout.icon])) : ""}<p class="message"
					>${this.message}</p
				></div
			>
			<div class="actions" dir=${layout.rtl ? "rtl" : "ltr"}
				>${layout.buttons.map(
      (button2, index) => lit.html`<button
							type="button"
							class=${index === layout.defaultIndex ? "default" : ""}
							?data-default=${index === layout.defaultIndex}
							data-result=${button2.result}
							@click=${() => this.choose(button2.result)}
							>${t(button2.label)}</button
						>`
    )}</div
			>`;
  }
};
var defineVbaMsgBox = chunkTZF262D7_cjs.definer("office-ui-vba-msgbox", () => OfficeUiVbaMsgBox);

// raw-css:src/vba/trust-bar.css?raw
var trust_bar_default = ":host {\n	position: relative;\n	display: block;\n	flex: none;\n}\n:host([hidden]) {\n	display: none !important;\n}\nbutton.details {\n	box-sizing: border-box;\n	flex: none;\n	min-height: var(--office-control-height);\n	padding: var(--office-space-1) var(--office-space-2);\n	border: var(--office-border-width) solid transparent;\n	border-radius: var(--office-radius);\n	background: transparent;\n	color: inherit;\n	font: inherit;\n	text-decoration: underline;\n	cursor: pointer;\n	touch-action: manipulation;\n}\nbutton.details:hover {\n	background: color-mix(in srgb, currentColor 10%, transparent);\n}\nbutton.details:focus-visible {\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: calc(var(--office-focus-offset) / 2);\n}\n.details-panel {\n	position: absolute;\n	inset-inline-end: var(--office-space-4);\n	top: 100%;\n	z-index: var(--office-z-popover);\n	box-sizing: border-box;\n	width: min(24rem, calc(100% - 2 * var(--office-space-4)));\n	padding: var(--office-space-3) var(--office-space-4);\n	border: var(--office-border-width) solid var(--office-border);\n	border-radius: var(--office-radius-md);\n	background: var(--office-popover);\n	color: var(--office-popover-foreground);\n	box-shadow: var(--office-shadow-lg);\n	font: var(--office-font-size-sm) / 1.4 var(--office-font);\n}\n.details-panel[hidden] {\n	display: none;\n}\n.details-panel h3 {\n	margin: 0 0 var(--office-space-2);\n	font-size: var(--office-font-size);\n	font-weight: 600;\n}\n.details-panel p,\n.details-panel ul {\n	margin: 0 0 var(--office-space-2);\n}\n.details-panel ul {\n	padding-inline-start: var(--office-space-5);\n}\n.details-panel code {\n	font-family: ui-monospace, 'Cascadia Mono', Consolas, monospace;\n}\n.publisher {\n	color: var(--office-muted-foreground);\n}\n@media (pointer: coarse) {\n	button.details {\n		min-height: var(--office-target-size-touch);\n	}\n}\n@media (forced-colors: active) {\n	button.details {\n		color: ButtonText;\n	}\n	.details-panel {\n		border-color: CanvasText;\n		background: Canvas;\n		color: CanvasText;\n	}\n	button.details:focus-visible {\n		outline-color: Highlight;\n	}\n}\n";

// src/vba/trust-bar.ts
var VBA_TRUST_EVENTS = {
  enable: "office-vba-trust-enable",
  dismiss: "office-vba-trust-dismiss",
  details: "office-vba-trust-details"
};
function vbaTrustBarState(model, t) {
  const close = t("dismissMacroWarning");
  switch (model.kind) {
    case "signed-untrusted":
      return {
        kind: "security",
        title: t("securityWarning"),
        message: model.message ?? (model.publisher ? t("trustSigned", { publisher: model.publisher }) : t("trustSignedUnknown")),
        actionLabel: t("enableContent"),
        closeLabel: close
      };
    case "suspicious":
      return {
        kind: "risk",
        title: t("securityRisk"),
        message: model.message ?? t("trustSuspicious"),
        closeLabel: close
      };
    case "internet":
      return {
        kind: "risk",
        title: t("securityRisk"),
        message: model.message ?? t("trustInternet"),
        closeLabel: close
      };
    default:
      return {
        kind: "security",
        title: t("securityWarning"),
        message: model.message ?? t("trustDisabled"),
        actionLabel: t("enableContent"),
        closeLabel: close
      };
  }
}
var OfficeUiVbaTrustBar = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static styles = chunkYKQC6SDC_cjs.controlStyles(trust_bar_default);
  static properties = {
    model: { attribute: false },
    locale: { type: String },
    strings: { attribute: false },
    detailsOpen: { attribute: false }
  };
  constructor() {
    super();
    this.model = { kind: "disabled" };
    this.locale = "";
    this.strings = null;
    this.detailsOpen = false;
  }
  /** Bring a blocked Run command to the consent control, or to Details on a blocked file. */
  focusConsent() {
    const message = this.renderRoot.querySelector("office-ui-message-bar");
    const action = message?.shadowRoot?.querySelector("button.action");
    (action ?? this.renderRoot.querySelector("button.details"))?.focus();
  }
  toggleDetails(open = !this.detailsOpen) {
    if (open === this.detailsOpen) return;
    this.detailsOpen = open;
    this.fire(VBA_TRUST_EVENTS.details, { open });
    if (!open) this.renderRoot.querySelector("button.details")?.focus();
  }
  onRequest(event) {
    event.stopPropagation();
    const { id } = event.detail;
    if (id === "action" && this.model.kind !== "suspicious" && this.model.kind !== "internet")
      this.fire(VBA_TRUST_EVENTS.enable, { model: this.model });
    else if (id === "close") this.fire(VBA_TRUST_EVENTS.dismiss, { model: this.model });
  }
  onKey(event) {
    if (event.key === "Escape" && this.detailsOpen) {
      event.preventDefault();
      event.stopPropagation();
      this.toggleDetails(false);
    }
  }
  willUpdate(changed) {
    this.setAttribute("data-kind", this.model.kind);
    if (changed.has("model") && changed.get("model") !== void 0) this.detailsOpen = false;
  }
  render() {
    const t = vbaTranslator(vbaUiStrings(this.locale, this.strings));
    const autoExec = this.model.autoExec ?? [];
    return lit.html`<office-ui-message-bar
				.state=${vbaTrustBarState(this.model, t)}
				@office-message-bar-request=${this.onRequest}
				@keydown=${this.onKey}
				><button
					type="button"
					class="details"
					aria-expanded=${this.detailsOpen ? "true" : "false"}
					aria-controls="details"
					@click=${() => this.toggleDetails()}
					>${t("details")}</button
				></office-ui-message-bar
			><section
				@keydown=${this.onKey}
				id="details"
				class="details-panel"
				aria-labelledby="details-title"
				?hidden=${!this.detailsOpen}
				><h3 id="details-title">${t("autoExecTitle")}</h3>${autoExec.length ? lit.html`<p>${t("autoExecIntro")}</p
								><ul
									>${autoExec.map((name) => lit.html`<li><code>${name}</code></li>`)}</ul
								>` : lit.html`<p>${t("autoExecNone")}</p>`}${this.model.publisher ? lit.html`<p class="publisher">${this.model.publisher}</p>` : lit.nothing}</section
			>`;
  }
};
var defineVbaTrustBar = chunkTZF262D7_cjs.definer("office-ui-vba-trust-bar", () => OfficeUiVbaTrustBar, [
  chunkJRDBDVHA_cjs.defineMessageBar
]);

// raw-css:src/vba/user-form.css?raw
var user_form_default = ":host {\n	display: contents;\n}\ndialog {\n	position: fixed;\n	inset: 0;\n	z-index: calc(var(--office-z-popover) + 150);\n	width: max-content;\n	min-width: min(14rem, calc(100vw - var(--office-space-6)));\n	max-width: calc(100vw - var(--office-space-6));\n	max-height: var(--office-dialog-max-height);\n	box-sizing: border-box;\n	padding: 0;\n	margin: auto;\n	overflow: hidden;\n	border: var(--office-border-width) solid var(--office-border);\n	border-radius: var(--office-radius-lg);\n	background: var(--office-popover);\n	color: var(--office-popover-foreground);\n	box-shadow: var(--office-shadow-lg);\n	font: var(--office-font-size) / 1.3 var(--office-font);\n}\ndialog[open] {\n	display: flex;\n	flex-direction: column;\n}\ndialog::backdrop {\n	background: var(--office-overlay);\n}\nheader {\n	display: flex;\n	gap: var(--office-space-4);\n	align-items: center;\n	justify-content: space-between;\n	padding: var(--office-space-3) var(--office-space-3) var(--office-space-3) var(--office-space-5);\n	border-bottom: var(--office-border-width) solid var(--office-border);\n}\nheader div {\n	min-width: 0;\n}\n#kind {\n	color: var(--office-muted-foreground);\n	font-size: var(--office-font-size-sm);\n}\nh2 {\n	margin: 0;\n	font-weight: 600;\n	font-size: var(--office-font-size-lg);\n	overflow: hidden;\n	white-space: nowrap;\n	text-overflow: ellipsis;\n	max-width: min(22rem, 55vw);\n}\n.viewport {\n	overflow: auto;\n}\n.body {\n	position: relative;\n	overflow: hidden;\n}\n.body > * {\n	position: absolute;\n	box-sizing: border-box;\n	overflow: hidden;\n}\nbutton,\ninput {\n	box-sizing: border-box;\n	margin: 0;\n	font: inherit;\n	color: var(--office-foreground);\n	border: var(--office-border-width) solid var(--office-border);\n	border-radius: var(--office-radius-md);\n}\ninput[type='text'] {\n	background: var(--office-background);\n	padding-inline: var(--office-space-2);\n}\nlabel {\n	display: flex;\n	gap: var(--office-space-2);\n	align-items: center;\n}\ninput[type='checkbox'] {\n	accent-color: var(--office-accent);\n}\nbutton {\n	background: var(--office-surface);\n	cursor: pointer;\n}\nbutton:hover:enabled {\n	background: var(--office-selected);\n}\n.close {\n	flex: none;\n	width: var(--office-control-height-lg);\n	height: var(--office-control-height-lg);\n	font-size: var(--office-font-size-lg);\n	border-color: transparent;\n	background: transparent;\n}\n:disabled,\n[aria-disabled='true'] {\n	opacity: 0.65;\n	cursor: default;\n}\n:is(button, input):focus-visible {\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: var(--office-focus-offset);\n}\n";

// src/vba/user-form.ts
var OfficeUiVbaUserForm = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static styles = chunkYKQC6SDC_cjs.controlStyles(user_form_default);
  static properties = {
    design: { attribute: false },
    model: { attribute: false },
    locale: { type: String },
    action: { attribute: false }
  };
  #prior = null;
  #edits = /* @__PURE__ */ new Map();
  constructor() {
    super();
    this.design = null;
    this.model = null;
    this.locale = "";
    this.action = null;
  }
  connectedCallback() {
    const focused = chunkRC3VAESC_cjs.modalActiveElement(this.ownerDocument);
    this.#prior = focused instanceof HTMLElement ? focused : null;
    super.connectedCallback();
  }
  disconnectedCallback() {
    this.#edits.clear();
    super.disconnectedCallback();
    if (this.#prior?.isConnected) this.#prior.focus();
    this.#prior = null;
  }
  updated() {
    const dialog = this.renderRoot.querySelector("dialog");
    if (!dialog || dialog.open) return;
    if (this.model?.modal && dialog.showModal) dialog.showModal();
    else if (dialog.show) dialog.show();
    else dialog.open = true;
    const first = dialog.querySelector(".body :is(input,button):enabled");
    (first ?? dialog.querySelector("button"))?.focus();
  }
  #dismiss(event) {
    event.preventDefault();
    event.stopPropagation();
    void this.action?.({ kind: "hide" });
  }
  #onKey(event) {
    event.stopPropagation();
    if (event.key === "Escape" && !event.isComposing) this.#dismiss(event);
    if (event.key !== "Tab" || !this.model?.modal) return;
    const stops = chunkRC3VAESC_cjs.modalFocusableElements(event.currentTarget);
    const active = chunkRC3VAESC_cjs.modalActiveElement(this.ownerDocument);
    if (active === (event.shiftKey ? stops[0] : stops.at(-1))) {
      event.preventDefault();
      (event.shiftKey ? stops.at(-1) : stops[0])?.focus();
    }
  }
  async #input(name, event) {
    const value = event.currentTarget.value;
    const action = { kind: "input", name, value };
    this.#edits.set(name, action);
    try {
      await this.action?.(action);
    } finally {
      if (this.#edits.get(name) === action) {
        this.#edits.delete(name);
        if (this.isConnected) this.requestUpdate();
      }
    }
  }
  #control(site, item) {
    if (!item.visible) return lit.nothing;
    const { name } = site;
    const disabled = !this.model?.enabled || !item.enabled;
    const bounds = styleMap_js.styleMap({
      left: site.left + "pt",
      top: site.top + "pt",
      width: site.width + "pt",
      height: site.height + "pt"
    });
    const click = () => void this.action?.({ kind: "click", name });
    switch (site.kind) {
      case "Label":
        return lit.html`<span class="label" style=${bounds} aria-disabled=${String(disabled)}
					>${item.caption}</span
				>`;
      case "TextBox":
        return lit.html`<input
					type="text"
					aria-label=${name}
					style=${bounds}
					?disabled=${disabled}
					maxlength="32767"
					autocomplete="off"
					spellcheck="false"
					.value=${live_js.live(this.#edits.get(name)?.value ?? String(item.value))}
					@input=${(event) => void this.#input(name, event)}
				/>`;
      case "CommandButton":
        return lit.html`<button
					type="button"
					style=${bounds}
					?disabled=${disabled}
					aria-label=${item.caption || name}
					@click=${click}
					>${item.caption}</button
				>`;
      case "CheckBox":
        return lit.html`<label style=${bounds}
					><input
						type="checkbox"
						aria-label=${item.caption || name}
						?disabled=${disabled}
						.checked=${live_js.live(item.value === true)}
						@change=${click}
					/>${item.caption}</label
				>`;
    }
  }
  render() {
    const { design, model } = this;
    if (!design || !model?.visible) return lit.nothing;
    const strings = vbaUiStrings(this.locale);
    const sites = design.controls.map((site, index) => ({ site, index }));
    sites.sort((a, b) => (a.site.tabIndex ?? 32768) - (b.site.tabIndex ?? 32768));
    return lit.html`<dialog
			aria-labelledby="kind caption"
			aria-modal=${String(model.modal)}
			@cancel=${this.#dismiss}
			@keydown=${this.#onKey}
		>
			<header>
				<div>
					<span id="kind">VBA · ${strings.kindForm}</span>
					<h2 id="caption"><bdi>${model.caption || model.name}</bdi></h2>
				</div>
				<button
					type="button"
					class="close"
					aria-label=${strings.close}
					title=${strings.close}
					@click=${this.#dismiss}
					>×</button
				>
			</header>
			<div class="viewport">
				<div
					class="body"
					style=${styleMap_js.styleMap({ width: design.width + "pt", height: design.height + "pt" })}
				>
					${sites.map(({ site, index }) => this.#control(site, model.controls[index]))}
				</div>
			</div>
		</dialog>`;
  }
};
var defineVbaUserForm = chunkTZF262D7_cjs.definer("office-ui-vba-user-form", () => OfficeUiVbaUserForm);

// raw-css:src/vba/basic-picker.css?raw
var basic_picker_default = ":host {\n	display: contents;\n}\noffice-ui-dialog::part(box) {\n	width: min(28rem, calc(100vw - var(--office-space-6)));\n}\np {\n	margin: 0 0 var(--office-space-3);\n	line-height: 1.45;\n}\n.entries {\n	display: grid;\n	gap: var(--office-space-1);\n	max-height: 45vh;\n	overflow: auto;\n	padding: var(--office-space-1);\n	border: var(--office-border-width) solid var(--office-border);\n	border-radius: var(--office-radius-md);\n}\nlabel {\n	display: flex;\n	align-items: center;\n	gap: var(--office-space-2);\n	padding: var(--office-space-2);\n	cursor: pointer;\n	border-radius: var(--office-radius-sm);\n}\nbdi {\n	overflow-wrap: anywhere;\n}\nlabel:hover {\n	background: var(--office-selected);\n}\ninput {\n	margin: 0;\n	accent-color: var(--office-accent);\n}\n.actions {\n	display: flex;\n	flex-wrap: wrap;\n	gap: var(--office-space-2);\n	justify-content: flex-end;\n}\nbutton {\n	min-height: var(--office-control-height-lg);\n	min-width: var(--office-dialog-button-min-width);\n	padding: var(--office-space-1) var(--office-space-3);\n	border: var(--office-border-width) solid var(--office-border);\n	border-radius: var(--office-radius-md);\n	background: var(--office-surface);\n	color: var(--office-foreground);\n	font: inherit;\n	cursor: pointer;\n}\nbutton.primary {\n	background: var(--office-accent);\n	color: var(--office-accent-foreground);\n	border-color: var(--office-accent);\n}\nbutton:disabled {\n	opacity: 0.6;\n	cursor: default;\n}\n:is(input, button):focus-visible {\n	outline: var(--office-focus-width) solid var(--office-ring);\n	outline-offset: var(--office-focus-offset);\n}\n[role='alert'] {\n	margin-top: var(--office-space-2);\n	color: var(--office-danger);\n}\n";

// src/vba/basic-picker.ts
var OfficeUiVbaBasicPicker = class extends chunkYKQC6SDC_cjs.OfficeElement {
  static styles = chunkYKQC6SDC_cjs.controlStyles(basic_picker_default);
  static properties = {
    entries: { attribute: false },
    selection: { attribute: false },
    locale: { type: String },
    busy: { type: Boolean },
    forCopy: { attribute: false },
    unavailable: { type: Boolean }
  };
  choose;
  cancel;
  constructor() {
    super();
    this.entries = [];
    this.selection = /* @__PURE__ */ new Set();
    this.locale = "";
    this.busy = false;
    this.forCopy = false;
    this.unavailable = false;
  }
  connectedCallback() {
    chunkRJOR6XNG_cjs.defineDialog(this.ownerDocument.defaultView?.customElements);
    super.connectedCallback();
  }
  #toggle(entry) {
    if (this.busy) return;
    const items = new Set(this.selection);
    if (!items.delete(entry)) items.add(entry);
    this.selection = items;
    this.unavailable = false;
  }
  render() {
    const s = vbaUiStrings(this.locale);
    const title = this.forCopy ? s.basicCopyTitle : s.basicTitle;
    const action = this.forCopy ? this.selection.size ? s.basicCopySelected : s.basicCopyNone : s.basicNext;
    return lit.html`<office-ui-dialog
			open
			.heading=${title}
			.closeLabel=${s.close}
			@office-dialog-close=${() => this.cancel?.()}
		>
			<p>${this.forCopy ? s.basicCopyIntro : s.basicIntro}</p>
			<div class="entries" role="group" aria-label=${title}>
				${this.entries.map(
      (entry) => lit.html`<label>
							<input
								type="checkbox"
								.checked=${this.selection.has(entry)}
								?disabled=${this.busy}
								@change=${() => this.#toggle(entry)}
							/>
							<bdi>${entry.library}.${entry.name}</bdi>
						</label>`
    )}
			</div>
			${this.unavailable ? lit.html`<p role="alert">${s.basicUnavailable}</p>` : lit.nothing}
			<div slot="footer" class="actions">
				<button type="button" @click=${() => this.cancel?.()}>${s.cancel}</button>
				<button
					type="button"
					class="primary"
					?disabled=${!this.forCopy && !this.selection.size || this.busy}
					@click=${() => this.choose?.(this.entries.filter((entry) => this.selection.has(entry)))}
					>${action}</button
				>
			</div>
		</office-ui-dialog>`;
  }
};
var defineVbaBasicPicker = chunkTZF262D7_cjs.definer(
  "office-ui-vba-basic-picker",
  () => OfficeUiVbaBasicPicker
);

// src/vba/vba-dialogs.ts
function showVbaMsgBox(host, options) {
  return chunkJRDBDVHA_cjs.queueMessageDialog({
    tag: "office-ui-vba-msgbox",
    define: defineVbaMsgBox,
    host,
    ...options.signal ? { signal: options.signal } : {},
    fallback: 0,
    result: (detail) => detail.button ?? 0,
    configure: (element) => {
      const box = element;
      box.buttons = options.buttons ?? 0;
      box.locale = options.locale ?? "";
      box.strings = options.strings ?? null;
      box.heading = options.title ?? "";
      box.message = options.prompt;
    }
  });
}
function askVbaInputBox(host, options) {
  return chunkJRDBDVHA_cjs.queueMessageDialog({
    tag: "office-ui-vba-inputbox",
    define: defineVbaInputBox,
    host,
    ...options.signal ? { signal: options.signal } : {},
    fallback: { cancelled: true, value: "" },
    result: (detail) => ({ cancelled: !detail.confirmed, value: detail.value }),
    configure: (element) => {
      const box = element;
      box.locale = options.locale ?? "";
      box.strings = options.strings ?? null;
      box.heading = options.title || vbaUiStrings(options.locale, options.strings).defaultTitle;
      box.message = options.prompt;
      box.value = options.defaultValue ?? "";
    }
  });
}

// src/vba/index.ts
function registerVbaElements(registry) {
  defineVbaMacrosDialog(registry);
  defineVbaTrustBar(registry);
  defineVbaUserForm(registry);
  defineVbaBasicPicker(registry);
  defineVbaMsgBox(registry);
  defineVbaInputBox(registry);
  defineVbaProjectTree(registry);
  defineVbaCodePane(registry);
  defineVbaEditor(registry);
}

// src/vba/session/edits.ts
function appendSub(code, name) {
  const body = code.replace(/(\r\n)+$/, "");
  const lead = body ? `${body}\r
\r
` : "";
  const next = `${lead}Sub ${name}()\r
\r
End Sub\r
`;
  return { code: next, line: lead.split("\r\n").length + 1 };
}
var END_SUB = /^\s*End\s+Sub\s*(?:'.*)?$/i;
var DECLARATION = /^\s*(?:(?:Public|Private|Friend)\s+)?(?:Static\s+)?(?:Sub|Function|Property)\s+/i;
function removeSub(code, line, endLine) {
  const lines = code.split("\r\n");
  const start = line - 1;
  if (start < 0 || start >= lines.length) return code;
  const limit = Math.min(lines.length, endLine ?? lines.length);
  let end = start + 1;
  while (end < limit && !END_SUB.test(lines[end] ?? "")) {
    if (DECLARATION.test(lines[end] ?? "")) return code;
    end++;
  }
  if (end >= limit || endLine !== void 0 && end + 1 !== endLine) return code;
  if (end + 1 < lines.length && (lines[end + 1] ?? "").trim() === "" && end + 2 < lines.length)
    end++;
  lines.splice(start, end - start + 1);
  return lines.join("\r\n");
}
var EXCEL_BASES = {
  "0{00020819-0000-0000-c000-000000000046}": "Workbook",
  "0{00020820-0000-0000-c000-000000000046}": "Worksheet",
  "0{00020821-0000-0000-c000-000000000046}": "Chart"
};
function documentClassOf(product, module) {
  if (module.kind !== "document") return void 0;
  if (product === "excel") {
    const base = vba.splitVbaModuleSource(module.source).attributes.find(
      (item) => item.name.toLowerCase() === "vb_base"
    );
    const known = base && EXCEL_BASES[base.value.toLowerCase()];
    if (known) return known;
    return module.name.toLowerCase() === "thisworkbook" ? "Workbook" : "Worksheet";
  }
  if (product === "word" || product === "visio") return "Document";
  return void 0;
}
var OPEN_EVENTS = {
  excel: { cls: "Workbook", event: "Open" },
  word: { cls: "Document", event: "Open" },
  visio: { cls: "Document", event: "DocumentOpened" },
  powerpoint: void 0
};
var OPEN_MACROS = {
  excel: ["auto_open"],
  word: ["autoopen"],
  visio: [],
  powerpoint: []
};
function openActions(product, project) {
  const open = OPEN_EVENTS[product];
  const modules = new Map(project.runnableModules().map((module) => [module.name, module]));
  const events = [];
  const macros = [];
  for (const { module, procedure } of project.autoExecProcedures()) {
    const auto = procedure.autoExec;
    const owner = modules.get(module);
    if (!auto || !owner) continue;
    const label = `${module}.${procedure.name}`;
    if (auto.kind === "document-event" && open) {
      if (documentClassOf(product, owner) === open.cls && auto.object.toLowerCase() === open.cls.toLowerCase() && auto.event.toLowerCase() === open.event.toLowerCase())
        events.push({ kind: "event", module, event: open.event, label });
    } else if (auto.kind === "auto-macro" && owner.kind === "standard") {
      const event = auto.event.toLowerCase();
      const isOpen = OPEN_MACROS[product].includes(event) || product === "word" && event === "main" && auto.object.toLowerCase() === "autoopen";
      if (isOpen) macros.push({ kind: "macro", name: label, label });
    }
  }
  return [...events, ...macros];
}
function trustModelOf(read, product, t) {
  switch (read.status) {
    case "none":
      return null;
    case "untrusted":
      return { kind: "suspicious", message: t("projectUntrusted") };
    case "unreadable":
      return { kind: "suspicious", message: t("projectUnreadable") };
    default: {
      const autoExec = openActions(product, read.project).map((action) => action.label);
      return { kind: read.project.signature.signed ? "signed-untrusted" : "disabled", autoExec };
    }
  }
}

// src/vba/host/bootstrap.ts
var VBA_SANDBOX_START = "ooxml-vba-start";
var VBA_SANDBOX_SCRIPT = `(() => {
	let started = false;
	addEventListener('message', (event) => {
		const data = event.data;
		const ports = event.ports;
		if (started || event.source !== parent || !data || data.type !== '${VBA_SANDBOX_START}') return;
		if (typeof data.source !== 'string' || ports.length !== 2) return;
		started = true;
		const control = ports[1];
		const fail = (message) => control.postMessage({ type: 'error', message: String(message || 'The macro Worker failed.') });
		try {
			const url = URL.createObjectURL(new Blob([data.source], { type: 'text/javascript' }));
			const worker = new Worker(url, { name: 'ooxml-vba-port' });
			worker.addEventListener('error', (error) => {
				error.preventDefault();
				fail(error.message);
			});
			worker.addEventListener('messageerror', () => fail('The macro Worker received a message it could not read.'));
			worker.postMessage({ type: 'ooxml-vba-port' }, [ports[0]]);
		} catch (error) {
			fail(error && error.message);
		}
	});
})();`;
var VBA_SANDBOX_SCRIPT_HASH = "'sha256-4NE2Xp5AFlVfPxutGjnGdydqXIT+cUOFIRX9hp8r0Ms='";
var VBA_SANDBOX_POLICY = [
  "default-src 'none'",
  `script-src ${VBA_SANDBOX_SCRIPT_HASH}`,
  "worker-src blob:",
  "connect-src 'none'",
  "img-src 'none'",
  "style-src 'none'",
  "font-src 'none'",
  "media-src 'none'",
  "object-src 'none'",
  "frame-src 'none'",
  "form-action 'none'",
  "base-uri 'none'"
].join("; ");
function vbaSandboxDocument() {
  return `<!doctype html><html><head><meta charset="utf-8"><meta http-equiv="Content-Security-Policy" content="${VBA_SANDBOX_POLICY}"></head><body><script>${VBA_SANDBOX_SCRIPT}</script></body></html>`;
}

// src/vba/host/sandbox.ts
async function workerSource(option) {
  if (typeof option === "string") return option;
  if (option) return option();
  const { VBA_WORKER_SOURCE } = await import('ooxml-core/vba/worker-source');
  if (!VBA_WORKER_SOURCE)
    throw new Error(
      "The macro Worker script is only in the built ooxml-core/vba/worker-source entry; pass workerSource when running from source."
    );
  return VBA_WORKER_SOURCE;
}
function loaded(frame, timeout) {
  return new Promise((resolve, reject) => {
    const timer = setTimeout(() => {
      frame.removeEventListener("load", done);
      reject(new Error("The macro sandbox did not load."));
    }, timeout);
    const done = () => {
      clearTimeout(timer);
      resolve();
    };
    frame.addEventListener("load", done, { once: true });
  });
}
async function createVbaSandboxChannel(options = {}) {
  const source = await workerSource(options.workerSource);
  const container = options.container ?? document.body;
  const frame = container.ownerDocument.createElement("iframe");
  frame.setAttribute("sandbox", "allow-scripts");
  frame.setAttribute("aria-hidden", "true");
  frame.setAttribute("tabindex", "-1");
  frame.setAttribute("title", "Macro sandbox");
  frame.setAttribute("referrerpolicy", "no-referrer");
  frame.style.cssText = "position:absolute;width:0;height:0;border:0;visibility:hidden";
  frame.srcdoc = vbaSandboxDocument();
  const ready = loaded(frame, options.loadTimeoutMillis ?? 1e4);
  container.append(frame);
  try {
    await ready;
  } catch (error) {
    frame.remove();
    throw error;
  }
  const target = frame.contentWindow;
  if (!target) {
    frame.remove();
    throw new Error("The macro sandbox has no window.");
  }
  const work = new MessageChannel();
  const control = new MessageChannel();
  target.postMessage({ type: VBA_SANDBOX_START, source }, "*", [work.port2, control.port2]);
  let stopped = false;
  return {
    postMessage(message) {
      if (!stopped) work.port1.postMessage(message);
    },
    onMessage(listener) {
      const onWork = (event) => listener(event.data);
      const onControl = (event) => {
        const data = event.data;
        if (data?.type !== "error") return;
        const message = typeof data.message === "string" ? data.message.slice(0, 1024) : "";
        listener({ type: "fault", message: message || "The macro Worker failed." });
      };
      work.port1.addEventListener("message", onWork);
      control.port1.addEventListener("message", onControl);
      work.port1.start();
      control.port1.start();
      return () => {
        work.port1.removeEventListener("message", onWork);
        control.port1.removeEventListener("message", onControl);
      };
    },
    terminate() {
      if (stopped) return;
      stopped = true;
      work.port1.close();
      control.port1.close();
      frame.remove();
    }
  };
}
var FormView = class {
  constructor(host, design, locale, run) {
    this.host = host;
    this.design = design;
    this.locale = locale;
    this.run = run;
  }
  host;
  design;
  locale;
  run;
  #element;
  binding;
  show(state) {
    if (!state.visible) {
      this.#element?.remove();
      this.#element = void 0;
      return;
    }
    const element = this.#element;
    if (element) {
      element.model = state;
      return;
    }
    const view = (this.host.ownerDocument ?? this.host).createElement(
      "office-ui-vba-user-form"
    );
    view.design = this.design;
    view.locale = this.locale();
    view.model = state;
    let tail = Promise.resolve();
    let pending = 0;
    view.action = (action) => {
      if (pending >= 64 || view !== this.#element) return Promise.resolve();
      pending++;
      const run = () => this.run(state.modal, async () => {
        if (this.#element !== view || !view.isConnected) return;
        const form = this.binding;
        if (action.kind === "hide") return form.hide();
        const control = view.model?.controls.find((c) => c.name === action.name);
        if (!control?.visible || !control.enabled || !view.model?.enabled) return;
        return action.kind === "input" ? form.input(action.name, action.value) : form.click(action.name);
      });
      tail = tail.then(run, run).finally(() => {
        pending--;
      });
      return tail;
    };
    this.#element = view;
    this.host.appendChild(view);
  }
};
function projectForms(project, modules, objects, host, locale, run$1) {
  const bindings = /* @__PURE__ */ new Map();
  if (!host || !run$1) return bindings;
  const views = [];
  let controls = 0;
  const options = [];
  for (const module of modules) {
    if (module.kind !== "form") continue;
    const design = project.userForm(module.name);
    if (!design) continue;
    const controlsForForm = design.controls;
    if (!controlsForForm.every((c) => {
      switch (c.kind) {
        case "CheckBox":
          return !c.tripleState && typeof c.value === "boolean";
        case "TextBox":
          return !c.multiLine && typeof c.value === "string";
        case "Label":
        case "CommandButton":
          return true;
        default:
          return false;
      }
    }))
      continue;
    controls += design.controls.length;
    if (views.length === 32 || controls > 512) return bindings;
    const view = new FormView(host, design, locale, run$1);
    views.push(view);
    options.push({
      module,
      caption: design.caption,
      showModal: design.showModal,
      controls: controlsForForm,
      allowModal: true,
      onChange: (state) => view.show(state)
    });
  }
  if (options.length) {
    run.bindVbaUserForms(objects, options).forEach((binding, index) => {
      views[index].binding = binding;
      bindings.set(binding.module.name, binding);
    });
  }
  return bindings;
}

// src/vba/session/run.ts
var VbaRunBridge = class {
  #options;
  #runner = null;
  #objects = null;
  #loadedRevision = -1;
  #loaded;
  #worksheetEvents;
  #workbookEvents;
  #lifetime;
  #forms = /* @__PURE__ */ new Map();
  constructor(options) {
    this.#options = options;
  }
  get busy() {
    return !!this.#runner?.busy;
  }
  #ensure() {
    if (this.#runner) return this.#runner;
    const options = this.#options;
    this.#objects = new run.VbaHostObjects();
    this.#runner = new run.VbaRunner({
      start: options.start ?? (() => createVbaSandboxChannel()),
      objects: this.#objects,
      ...options.limits ? { limits: options.limits } : {},
      debug: options.debug,
      ...options.onPause && { onPause: options.onPause },
      ui: {
        msgBox: (prompt, buttons, title, signal) => {
          return showVbaMsgBox(options.dialogHost(), {
            prompt,
            buttons,
            title: title || options.appName,
            locale: options.locale(),
            signal
          });
        },
        inputBox: async (prompt, title, defaultValue, signal) => {
          const answer = await askVbaInputBox(options.dialogHost(), {
            prompt,
            title: title || options.appName,
            defaultValue,
            locale: options.locale(),
            signal
          });
          return answer.cancelled ? null : answer.value;
        }
      }
    });
    return this.#runner;
  }
  /** Loads the project when it changed since the last load; returns the load's diagnostics. */
  async load(project, revision) {
    if (revision === this.#loadedRevision && this.#loaded && this.#runner?.isLoaded(this.#loaded))
      return null;
    this.dispose();
    const runner = this.#ensure();
    const objects = this.#objects;
    this.#lifetime = new AbortController();
    const basic = !("host" in project);
    const host = await this.#options.officeHost?.(this.#lifetime.signal, basic);
    if (this.#runner !== runner) return null;
    const office = host?.(objects);
    const documentObjects = [];
    const modules = project.runnableModules();
    const forms = basic ? /* @__PURE__ */ new Map() : projectForms(
      project,
      modules,
      objects,
      this.#options.dialogHost(),
      this.#options.locale,
      this.#options.runForm
    );
    this.#forms = forms;
    for (const form of forms.values()) documentObjects.push(form.documentObject);
    for (const module of modules) {
      const cls = documentClassOf(this.#options.product, module);
      if (!cls) continue;
      if (!objects.classes().some((item) => item.name === cls))
        objects.defineClass({ name: cls, members: [] });
      const object = office?.documentObject?.(module.name, cls) ?? objects.add(cls, {});
      documentObjects.push({ module: module.name, object });
    }
    const loaded2 = await runner.load({
      modules: modules.map((module) => forms.get(module.name)?.module ?? module),
      documentObjects,
      ...office && { globals: office.globals },
      ...office?.constants && { constants: office.constants },
      ...office?.globalObject && { globalObject: office.globalObject },
      ...basic ? project.projectName ? { projectName: project.projectName } : {} : { projectName: project.name }
    });
    if (this.#runner === runner) {
      for (const form of forms.values()) {
        const ready = await form.initialize(runner, loaded2, { defer: true });
        if (this.#runner !== runner) return null;
        if (!ready.ok) {
          this.dispose();
          throw new Error(ready.error?.description ?? ready.message ?? ready.status);
        }
      }
      this.#loadedRevision = revision;
      this.#loaded = loaded2;
      this.#worksheetEvents = basic ? void 0 : office?.worksheetEvents;
      this.#workbookEvents = basic ? void 0 : office?.workbookEvents;
    }
    return loaded2;
  }
  acceptsWorksheetEvent(revision, kind) {
    if (this.#runner?.handlingRequest) return false;
    if (this.#loadedRevision !== revision) return true;
    const event = kind.toLowerCase();
    return !!this.#worksheetEvents && !!this.#loaded?.procedures.some((p) => {
      const name = p.name.toLowerCase();
      return name === "worksheet_" + event || name === "workbook_sheet" + event;
    });
  }
  async worksheetEvent(action) {
    const runner = this.#runner;
    const loaded2 = this.#loaded;
    if (!runner || !loaded2) return;
    for (const { module, event, args } of this.#worksheetEvents?.(action) ?? []) {
      if (!runner.isLoaded(loaded2)) return;
      const result = await runner.fireEvent(module, event, args);
      if (!result.ok) return result;
    }
  }
  async workbookEvent(action) {
    const runner = this.#runner;
    const loaded2 = this.#loaded;
    if (!runner || !loaded2 || !runner.isLoaded(loaded2)) return;
    const entry = this.#workbookEvents?.(action)[0];
    if (entry) return runner.fireEvent(entry.module, entry.event, entry.args);
  }
  run(name, debug) {
    return this.#ensure().run(name, [], debug);
  }
  pause() {
    return this.#runner?.pause() ?? false;
  }
  /** Reads copies of a paused frame's variables; undefined when the run is not paused. */
  async evaluate(code, frame) {
    return this.#runner?.evaluate(code, frame);
  }
  /** Prints in a paused frame, as `evaluate` reads it. */
  async print(code, frame) {
    return this.#runner?.print(code, frame);
  }
  fireEvent(module, event) {
    return this.#ensure().fireEvent(module, event);
  }
  immediate(code) {
    return this.#ensure().immediate(code);
  }
  async reset() {
    if (this.#forms.size) return this.dispose();
    await this.#runner?.reset();
  }
  cancel() {
    this.#runner?.cancel();
  }
  dispose() {
    this.#lifetime?.abort();
    for (const form of this.#forms.values()) form.dispose();
    this.#forms.clear();
    this.#runner?.dispose();
    this.#runner = null;
    this.#objects = null;
    this.#loadedRevision = -1;
    this.#loaded = void 0;
    this.#worksheetEvents = void 0;
    this.#workbookEvents = void 0;
  }
};
var BasicSelection = class {
  constructor(kind, source) {
    this.kind = kind;
    this.source = source;
  }
  kind;
  source;
  #picker;
  #reading = false;
  #disposed = false;
  #snapshot;
  #entries;
  project;
  async #prepare(host, locale, strings, notice) {
    if (this.#disposed || this.#reading || this.#picker) return false;
    this.#reading = true;
    try {
      if (!this.#snapshot) {
        const source = await this.source();
        if (this.#disposed) return;
        this.#snapshot = source instanceof Uint8Array ? Uint8Array.from(source) : new Uint8Array(source.slice(0));
      }
      const bytes = this.#snapshot;
      const entries = this.#entries ??= await run.listOpenDocumentBasicModules(bytes, this.kind);
      if (this.#disposed) return;
      if (!entries.length) {
        notice(strings.basicEmpty);
        return;
      }
      const dialog = host.ownerDocument.createElement(
        "office-ui-vba-basic-picker"
      );
      this.#picker = dialog;
      dialog.entries = entries;
      dialog.locale = locale;
      return { bytes, dialog };
    } catch {
      if (!this.#disposed) notice(strings.basicUnavailable);
    } finally {
      this.#reading = false;
    }
  }
  async open(host, locale, strings, notice, picked) {
    const prepared = await this.#prepare(host, locale, strings, notice);
    if (!prepared || this.#disposed) return;
    const { bytes, dialog } = prepared;
    dialog.selection = new Set(
      dialog.entries.filter((e) => this.project?.module(e.name)?.library === e.library)
    );
    dialog.cancel = () => {
      if (this.#picker !== dialog) return;
      this.#picker = void 0;
      dialog.remove();
    };
    dialog.choose = async (selection) => {
      if (dialog.busy || !selection.length || this.#picker !== dialog) return;
      dialog.busy = true;
      let selected;
      try {
        selected = await run.inspectBasicVbaProject(bytes, this.kind, selection);
      } catch {
        dialog.unavailable = true;
        dialog.busy = false;
        return;
      }
      if (this.#picker !== dialog || this.#disposed || !dialog.isConnected) return;
      dialog.cancel?.();
      picked(selected);
    };
    host.append(dialog);
  }
  /** Save As is independent of the running project. Each new copy starts
   * with an empty selection, even if the user previously enabled modules. */
  async copy(host, locale, strings, notice) {
    const prepared = await this.#prepare(host, locale, strings, notice);
    if (this.#disposed) return false;
    if (!prepared) return prepared;
    const { bytes, dialog } = prepared;
    dialog.forCopy = true;
    return new Promise((resolve) => {
      const finish = (copy) => {
        if (this.#picker !== dialog) return;
        this.#picker = void 0;
        dialog.remove();
        resolve(copy);
      };
      dialog.cancel = () => finish(false);
      dialog.choose = (selection) => {
        if (this.#disposed || !dialog.isConnected || this.#picker !== dialog) return;
        finish(
          selection.length ? { basicModules: { source: bytes.slice(), modules: selection } } : {}
        );
      };
      host.append(dialog);
    });
  }
  dispose() {
    this.#disposed = true;
    this.#picker?.cancel?.();
    this.#snapshot = void 0;
  }
};

// src/vba/session/views.ts
var DOCUMENT_GROUP = {
  excel: "groupObjectsExcel",
  word: "groupObjectsWord",
  powerpoint: "groupObjectsPowerPoint",
  visio: "groupObjectsVisio"
};
function macrosModel(project, ability, documentName) {
  const macros = (project?.macros() ?? []).map((macro) => ({
    name: macro.name,
    qualifiedName: macro.qualifiedName,
    module: macro.module,
    ...macro.description ? { description: macro.description } : {},
    ...macro.shortcut ? { shortcut: macro.shortcut } : {},
    ...project?.module(macro.module)?.readOnly ? { readOnly: true } : {}
  }));
  return {
    macros,
    scopes: [{ id: "document", label: documentName }],
    scope: "document",
    canRun: ability.canRun,
    canDebug: !!project && !("locked" in project && project.locked),
    canEdit: ability.canEdit,
    hasOptions: !!project && "host" in project,
    hasShortcuts: !!project && "host" in project && project.host === "excel",
    ...ability.runReason ? { disabledReason: ability.runReason } : {},
    ...ability.editReason ? { editDisabledReason: ability.editReason } : {}
  };
}
var headerLines = (header2) => header2.match(/\r\n|\r|\n/g)?.length ?? 0;
function proceduresOf2(project, module) {
  return project.procedures(module).map((procedure) => ({
    name: procedure.name,
    line: procedure.line,
    kind: procedure.kind,
    ...procedure.autoExec?.kind === "document-event" ? { object: procedure.autoExec.object } : {}
  }));
}
function editorDiagnostics(diagnostics, headerOf) {
  const byModule = /* @__PURE__ */ new Map();
  for (const item of diagnostics) {
    const line = item.line - headerOf(item.module);
    if (line < 1) continue;
    const list = byModule.get(item.module.toLowerCase()) ?? [];
    list.push({ message: item.message, line, column: item.column, severity: item.severity });
    byModule.set(item.module.toLowerCase(), list);
  }
  return byModule;
}
function editorProject(project, product, ability, documentName, t, diagnostics = /* @__PURE__ */ new Map()) {
  const groups = [
    { kind: "document", label: t(DOCUMENT_GROUP[product]) },
    { kind: "form", label: t("groupForms") },
    { kind: "standard", label: t("groupModules") },
    { kind: "class", label: t("groupClassModules") }
  ];
  if (!project)
    return {
      name: "VBAProject",
      document: documentName,
      groups,
      modules: [],
      ...ability.canEdit ? {} : { readOnly: true, readOnlyReason: ability.editReason ?? "" }
    };
  if ("locked" in project && project.locked)
    return { name: project.name, document: documentName, groups, modules: [], locked: true };
  return {
    name: project.name,
    document: documentName,
    groups,
    canDebug: true,
    modules: project.modules().map((module) => ({
      id: module.name,
      name: module.name,
      kind: module.kind,
      source: module.code,
      ...module.readOnly ? { readOnly: true } : {},
      procedures: proceduresOf2(project, module.name),
      diagnostics: diagnostics.get(module.name.toLowerCase()) ?? []
    })),
    ...ability.canEdit ? {} : { readOnly: true, readOnlyReason: ability.editReason ?? "" }
  };
}

// src/vba/session/index.ts
var VbaDocumentSession = class {
  constructor(options) {
    this.options = options;
    registerVbaElements(options.dialogs.ownerDocument.defaultView?.customElements);
    this.#runner = new VbaRunBridge({
      product: options.product,
      appName: options.appName,
      dialogHost: () => options.dialogs,
      locale: options.locale,
      debug: (text) => this.#editor?.appendImmediate(text),
      onPause: (data, signal) => {
        const editor = this.#editor;
        if (this.#disposed || !this.#enabled || this.#project?.locked || !editor?.isConnected)
          return "stop";
        return editor.debug.hold(data, signal, this.#runner);
      },
      runForm: async (modal, run) => {
        const revision = this.#revision;
        if (this.#disposed || !this.#enabled) return;
        if (modal) {
          try {
            await run();
          } catch (error) {
            this.#notifyError(error);
          }
          return;
        }
        while (this.#busy && !this.#disposed && this.#revision === revision) await this.#idle;
        if (this.#revision === revision) await this.#execute(run);
      },
      ...options.startWorker ? { start: options.startWorker } : {},
      ...options.officeHost ? { officeHost: options.officeHost } : {}
    });
  }
  options;
  #runner;
  #events = new AbortController();
  #read = { status: "none" };
  #enabled = false;
  #basic;
  #disposed = false;
  #busy = false;
  #idle = Promise.resolve();
  #opening = false;
  #allowMacroSave = false;
  #worksheetError;
  #sheetActions = [];
  #revision = 0;
  #diagnostics = /* @__PURE__ */ new Map();
  #trustBars = /* @__PURE__ */ new Map();
  #macros;
  #editor;
  load(bytes, options) {
    return this.loadResult(() => vba.readVbaProject(bytes, options));
  }
  async loadResult(readProject) {
    this.#editor?.debug.reset();
    this.#basic?.dispose();
    this.#basic = void 0;
    this.#opening = true;
    this.#enabled = false;
    this.#allowMacroSave = false;
    this.#worksheetError = void 0;
    this.#read = { status: "none" };
    this.#clearTrust();
    this.#runner.dispose();
    const revision = ++this.#revision;
    try {
      const read = await readProject();
      if (this.#disposed || revision !== this.#revision) return;
      if (read.status === "ok" && read.project.host !== this.options.product) {
        this.block();
        return;
      }
      this.#read = read;
      this.#showTrust();
    } finally {
      if (revision === this.#revision) {
        this.#opening = false;
        this.syncWorksheets();
        this.refresh();
      }
    }
  }
  get #project() {
    return this.#read.status === "ok" ? this.#read.project : null;
  }
  get #runnable() {
    return this.#basic?.project ?? this.#project;
  }
  /** ProductVba creates a fresh session for an imported OpenDocument. */
  bindBasic(kind, source) {
    if (this.#disposed || this.#opening || this.#read.status !== "none" || this.#basic) return;
    const expected = kind === "spreadsheet" ? "excel" : kind === "text" ? "word" : "powerpoint";
    if (this.options.product !== expected) return this.block();
    this.#basic = new BasicSelection(kind, source);
  }
  async chooseBasicCopy() {
    if (this.#disposed || this.#busy) return false;
    if (this.#basic?.kind !== "spreadsheet") return;
    const locale = this.options.locale();
    return this.#basic.copy(
      this.options.dialogs,
      locale,
      vbaUiStrings(locale),
      (text) => this.options.onNotice(text)
    );
  }
  async chooseBasic(command) {
    const basic = this.#basic;
    if (!basic || this.#busy || this.#disposed) return;
    const locale = this.options.locale();
    await basic.open(
      this.options.dialogs,
      locale,
      vbaUiStrings(locale),
      (text) => this.options.onNotice(text),
      (project) => {
        if (this.#basic !== basic || this.#busy || this.#disposed) return;
        const current = basic.project;
        if (!current || current.modules().length !== project.modules().length || project.modules().some((m) => current.module(m.name)?.library !== m.library)) {
          this.#runner.dispose();
          this.#editor?.debug.reset();
          this.#enabled = false;
          this.#revision++;
          this.#clearTrust();
          this.#diagnostics = /* @__PURE__ */ new Map();
          basic.project = project;
          this.#showTrust();
        }
        if (command === "editor") this.openEditor(project.modules()[0]?.name);
        else this.openMacros();
      }
    );
  }
  get hasProjectChanges() {
    return this.#project?.changed === true;
  }
  get editRevision() {
    return this.#opening ? void 0 : this.#revision;
  }
  /** A changed sheet list invalidates the Worker's document objects. Never compile or run
   * against an ambiguous binding. A refused edit can be undone without losing the project. */
  syncWorksheets(rebind = false) {
    const project = this.#project;
    if (!project || project.host !== "excel" || this.#disposed || this.#opening || !this.options.worksheetModules)
      return;
    if (project.locked) {
      if (rebind) this.#resetSheetObjects();
      return;
    }
    let reload = rebind || !!this.#worksheetError;
    try {
      const sheets = this.options.worksheetModules();
      reload = project.syncWorksheetModules(sheets) || reload;
      this.#worksheetError = void 0;
      this.options.onWorksheetModules?.(
        project.modules().map((module) => module.name),
        project.hasDetachedWorksheetEdits,
        project.detachedWorksheetNames(),
        project.editedOriginalWorksheetNames()
      );
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error);
      const report = message !== this.#worksheetError;
      this.#worksheetError = message;
      this.options.onWorksheetModules?.([], true);
      if (report) this.#notifyError(error);
      reload = true;
    }
    if (reload && !this.#disposed) this.#resetSheetObjects();
  }
  #resetSheetObjects() {
    this.#sheetActions = [];
    this.#revision++;
    this.#runner.dispose();
    this.#diagnostics = /* @__PURE__ */ new Map();
    this.#clearTrust();
    this.#showTrust();
    this.refresh();
  }
  /** Only the document data survives detachment. Consent and the runner never do. */
  get editedProject() {
    const project = this.#project;
    return project?.changed ? project : void 0;
  }
  /** The format loader rejected the project's package relationships. */
  block() {
    this.#enabled = false;
    this.#basic?.dispose();
    this.#basic = void 0;
    this.#runner.dispose();
    this.#read = { status: "untrusted", suspicion: [], message: this.#t("projectUntrusted") };
    this.#showTrust();
    this.refresh();
  }
  get #t() {
    return vbaTranslator(vbaUiStrings(this.options.locale()));
  }
  get #ability() {
    const project = this.#project;
    if (this.#basic)
      return {
        canEdit: false,
        editReason: this.#t("basicReadOnly"),
        canRun: !!this.#basic.project && this.#enabled && !this.#busy,
        ...!this.#enabled ? { runReason: this.#t("enableToRun") } : {}
      };
    const denied = this.#read.status === "untrusted" ? this.#t("projectUntrusted") : this.#read.status === "unreadable" ? this.#t("projectUnreadable") : null;
    return {
      canRun: !!project && this.#enabled && !this.#busy && !this.#worksheetError,
      canEdit: !denied && !this.#worksheetError && !project?.locked && !this.options.readOnly() && !this.#busy && !this.#opening,
      ...this.#worksheetError ? { runReason: this.#worksheetError, editReason: this.#worksheetError } : !this.#enabled ? { runReason: denied ?? this.#t(project ? "enableToRun" : "macrosDisabled") } : {},
      ...project?.locked ? { editReason: this.#t("projectLocked") } : denied ? { editReason: denied } : {}
    };
  }
  #clearTrust() {
    for (const bar of this.#trustBars.values()) bar.remove();
    this.#trustBars.clear();
  }
  #showTrust() {
    this.#showTrustIn(this.options.notices);
    if (this.#editor?.isConnected) this.#showTrustIn(this.#editor);
    if (this.#macros?.open) this.#showTrustIn(this.#macros);
  }
  #showTrustIn(host) {
    if (this.#enabled) return;
    const selection = this.#basic?.project;
    const model = selection ? {
      kind: "disabled",
      autoExec: [],
      message: this.#t("basicTrust", {
        modules: selection.modules().map((m) => m.library + "." + m.name).join(", ")
      })
    } : trustModelOf(this.#read, this.options.product, this.#t);
    if (!model) return;
    const bar = this.#trustBars.get(host) ?? this.#createTrustBar(host);
    this.#trustBars.set(host, bar);
    bar.model = model;
    bar.locale = this.options.locale();
    if (bar.parentElement !== host) host.append(bar);
    return bar;
  }
  #createTrustBar(host) {
    const bar = this.options.notices.ownerDocument.createElement(
      "office-ui-vba-trust-bar"
    );
    if (host !== this.options.notices) bar.slot = "macro-trust";
    const signal = this.#events.signal;
    const restoreFocus = () => {
      if (host === this.#editor) this.#editor.codePane?.focusCode();
      if (host === this.#macros) this.#macros.focusName();
    };
    bar.addEventListener(
      VBA_TRUST_EVENTS.enable,
      () => {
        const project = this.#project;
        if (!project && !this.#basic?.project || this.#enabled || this.#disposed || !bar.isConnected || this.#trustBars.get(host) !== bar || host === this.#macros && !this.#macros.open)
          return;
        const revision = this.#revision;
        this.#enabled = true;
        this.#clearTrust();
        this.refresh();
        restoreFocus();
        if (!project) return;
        const actions = openActions(this.options.product, project);
        if (!actions.length) return;
        void this.#execute(async () => {
          for (const action of actions) {
            if (this.#disposed || revision !== this.#revision) return;
            const result = action.kind === "event" ? await this.#runner.fireEvent(action.module, action.event) : await this.#runner.run(action.name);
            if (!result.ok) return result;
          }
        });
      },
      { signal }
    );
    bar.addEventListener(
      VBA_TRUST_EVENTS.dismiss,
      () => {
        bar.remove();
        restoreFocus();
      },
      { signal }
    );
    return bar;
  }
  openMacros() {
    if (this.#disposed) return;
    this.#macros ??= this.#createMacros();
    this.refresh();
    if (!this.#macros.isConnected) this.options.dialogs.append(this.#macros);
    this.#macros.open = true;
    this.#showTrustIn(this.#macros);
  }
  #createMacros() {
    const dialog = this.options.dialogs.ownerDocument.createElement(
      "office-ui-vba-macros-dialog"
    );
    const signal = this.#events.signal;
    const detail = (event) => event.detail;
    dialog.addEventListener(
      VBA_MACROS_EVENTS.run,
      (event) => {
        const macro = detail(event).macro;
        if (!macro) return;
        if (this.#editor?.isConnected && this.#editor.debug.breakpoints.length)
          this.#runFromEditor(macro.qualifiedName, false);
        else void this.#execute(() => this.#runner.run(macro.qualifiedName));
      },
      { signal }
    );
    dialog.addEventListener(
      VBA_MACROS_EVENTS.stepInto,
      (event) => {
        const entry = this.#runnable?.macros().find((m) => m.qualifiedName === detail(event).macro?.qualifiedName);
        if (!entry || !this.#ability.canRun || this.#project?.locked) return;
        this.openEditor(entry.module);
        this.#runFromEditor(entry.qualifiedName, true);
      },
      { signal }
    );
    dialog.addEventListener(
      VBA_MACROS_EVENTS.edit,
      (event) => {
        const macro = detail(event).macro;
        if (!macro) return;
        const entry = this.#project?.macros().find((item) => item.qualifiedName === macro.qualifiedName);
        if (entry)
          this.openEditor(entry.module, this.#procedureLine(entry.module, entry.procedure));
      },
      { signal }
    );
    dialog.addEventListener(
      VBA_MACROS_EVENTS.create,
      (event) => {
        const name = detail(event).name;
        if (!isVbaMacroName(name)) return;
        this.#edit((project) => {
          const module = project.modules().find((item) => item.kind === "standard" && !item.readOnly) ?? project.addModule("standard");
          if (project.procedures(module.name).some((item) => item.name.toLowerCase() === name.toLowerCase()))
            return;
          const added = appendSub(module.code, name);
          project.setModuleCode(module.name, added.code);
          this.openEditor(module.name, added.line);
        });
      },
      { signal }
    );
    dialog.addEventListener(
      VBA_MACROS_EVENTS.optionsChange,
      (event) => {
        const { macro, description, shortcut } = detail(event);
        if (!macro || !this.#project || typeof description !== "string" || typeof shortcut !== "string")
          return;
        if (description === (macro.description ?? "") && shortcut === (macro.shortcut ?? ""))
          return;
        this.#edit(
          (project) => project.setMacroOptions(macro.qualifiedName, {
            description,
            ...project.host === "excel" && { shortcut }
          })
        );
      },
      { signal }
    );
    dialog.addEventListener(
      VBA_MACROS_EVENTS.delete,
      (event) => {
        const macro = detail(event).macro;
        const entry = this.#project?.macros().find((item) => item.qualifiedName === macro?.qualifiedName);
        if (!entry) return;
        const procedures = this.#project?.procedures(entry.module).filter((item) => item.name.toLowerCase() === entry.procedure.toLowerCase());
        const sub = procedures?.[0];
        const module = this.#project?.module(entry.module);
        if (!module || !sub?.isMacro || procedures?.length !== 1) return;
        const code = removeSub(module.code, sub.line, sub.endLine);
        if (code === module.code) {
          this.options.onNotice(this.#t("cannotDeleteMacro"));
          return;
        }
        this.#edit((project) => project.setModuleCode(module.name, code));
      },
      { signal }
    );
    return dialog;
  }
  #procedureLine(module, name) {
    return this.#project?.procedures(module).find((item) => item.name === name)?.line;
  }
  openEditor(module, line) {
    if (this.#disposed) return;
    this.#editor ??= this.#createEditor();
    this.refresh();
    if (!this.#editor.isConnected) this.options.dialogs.append(this.#editor);
    this.#showTrustIn(this.#editor);
    if (module) this.#editor.openModule(module, line);
  }
  #createEditor() {
    const editor = this.options.dialogs.ownerDocument.createElement(
      "office-ui-vba-editor"
    );
    editor.modal = true;
    editor.highlighter = vba.highlightVbaCode;
    const signal = this.#events.signal;
    const on2 = (type, fn) => {
      editor.addEventListener(type, (event) => fn(event.detail), { signal });
    };
    on2(
      VBA_EDITOR_EVENTS.sourceChange,
      ({ module, source, history }) => this.#edit((project) => project.setModuleCode(module, source, history))
    );
    on2(
      VBA_EDITOR_EVENTS.insert,
      ({ kind }) => this.#edit((project) => this.openEditor(project.addModule(kind).name))
    );
    on2(
      VBA_EDITOR_EVENTS.remove,
      ({ module }) => this.#edit((project) => project.removeModule(module))
    );
    on2(
      VBA_EDITOR_EVENTS.rename,
      ({ module, name }) => this.#edit((project) => {
        if (module === name) return;
        const commit = this.options.prepareModuleRename?.(
          module,
          name,
          project.macros().filter((macro) => macro.module.toLowerCase() === module.toLowerCase()).map((macro) => macro.procedure)
        );
        project.renameModule(module, name);
        commit?.();
        this.openEditor(name);
      })
    );
    const run = ({ module, procedure }, step2) => {
      if (!this.#enabled && this.#runnable) {
        this.#showTrustIn(editor)?.focusConsent();
        return;
      }
      if (procedure) this.#runFromEditor(`${module}.${procedure}`, step2);
      else this.openMacros();
    };
    on2(VBA_EDITOR_EVENTS.run, (entry) => run(entry, false));
    on2(VBA_EDITOR_EVENTS.stepInto, (entry) => run(entry, true));
    on2(VBA_EDITOR_EVENTS.pause, () => this.#runner.pause());
    on2(
      VBA_EDITOR_EVENTS.immediate,
      ({ text }) => void this.#execute(() => this.#runner.immediate(text))
    );
    on2(VBA_EDITOR_EVENTS.reset, () => {
      if (this.#busy) this.#runner.cancel();
      else if (this.#enabled)
        void this.#runner.reset().catch((error) => this.#notifyError(error));
    });
    on2(VBA_EDITOR_EVENTS.close, () => {
      if (editor.debug.running) this.#runner.cancel();
      editor.remove();
    });
    return editor;
  }
  #runFromEditor(name, breakOnEntry) {
    const editor = this.#editor;
    if (!editor?.isConnected || this.#project?.locked || !this.#ability.canRun) return;
    void this.#execute(async () => {
      const project = this.#runnable;
      if (!project || !editor.isConnected || !this.#enabled || this.#project?.locked) return;
      const headers = new Map(
        project.runnableModules().map((m) => [m.name.toLowerCase(), headerLines(vba.splitVbaModuleSource(m.source).header)])
      );
      const settings = editor.debug.start(headers, breakOnEntry);
      try {
        return await this.#runner.run(name, settings);
      } finally {
        editor.debug.end();
      }
    });
  }
  #edit(change) {
    if (!this.#ability.canEdit || this.#disposed) return;
    try {
      const previous = this.#project;
      const modules = previous ? void 0 : this.options.documentModules?.();
      const project = previous ?? vba.createVbaProjectModel(this.options.product, modules ? { documentModules: modules } : {});
      this.#read = { status: "ok", project };
      try {
        change(project);
      } catch (error) {
        if (!previous) this.#read = { status: "none" };
        throw error;
      }
      this.#diagnostics = /* @__PURE__ */ new Map();
      this.#revision++;
      this.#runner.dispose();
      if (!previous) this.options.onProjectCreated?.();
      this.syncWorksheets();
      this.#showTrust();
      this.options.onChange();
    } catch (error) {
      this.#notifyError(error);
    } finally {
      this.refresh();
    }
  }
  /** Disabled, unassigned and ambiguous shortcuts leave the grid command untouched. */
  macroShortcut(key) {
    const project = this.#project;
    if (!key || project?.host !== "excel" || !this.#enabled || this.#worksheetError || this.#disposed || this.#busy || this.#opening || this.options.readOnly())
      return void 0;
    const matches = project.macros().filter((macro) => macro.shortcut === key);
    return matches.length === 1 ? matches[0]?.qualifiedName : void 0;
  }
  /** Only offer procedures the open Excel session can resolve without ambiguity. */
  buttonMacros() {
    const project = this.#project;
    if (!project || project.host !== "excel" || !this.#ability.canRun || this.#disposed || this.#opening || this.options.readOnly())
      return void 0;
    const names = /* @__PURE__ */ new Map();
    for (const macro of project.macros()) {
      const key = macro.qualifiedName.toLowerCase();
      names.set(key, names.has(key) ? null : macro.qualifiedName);
    }
    return [...names.values()].filter((name) => name !== null);
  }
  /** Resolve only macros listed by this project. Never evaluate an assignment as code. */
  runAssignedMacro(name) {
    const project = this.#project;
    if (!project || this.#disposed || this.#opening || this.#busy || this.#worksheetError || this.options.readOnly())
      return false;
    if (!this.#enabled) {
      this.#showTrust();
      this.options.onNotice(this.#t("enableToRun"));
      return true;
    }
    const target = name.toLowerCase();
    const matches = project.macros().filter(
      (macro2) => macro2.name.toLowerCase() === target || macro2.qualifiedName.toLowerCase() === target
    );
    const [macro] = matches;
    if (!macro || matches.length !== 1) return false;
    void this.#execute(() => this.#runner.run(macro.qualifiedName));
    return true;
  }
  get workbookEventsEnabled() {
    return this.#project?.host === "excel" && this.#enabled && !this.#disposed && !this.#opening && !this.#worksheetError && !this.options.readOnly();
  }
  /** Wait for a pending cell commit and its change handlers before saving or closing.
   * A command belongs only to the project that was active when it started. */
  async workbookEvent(action) {
    const project = this.#project;
    if (!project || !this.workbookEventsEnabled) return true;
    const revision = this.#revision;
    while (this.#busy && !this.#disposed && revision === this.#revision) await this.#idle;
    if (!this.workbookEventsEnabled || revision !== this.#revision || !this.#ability.canRun)
      return false;
    const name = "workbook_" + action.kind.toLowerCase();
    if (!project.autoExecProcedures().some(({ procedure }) => procedure.name.toLowerCase() === name))
      return true;
    let proceed = false;
    await this.#execute(async () => {
      const result = await this.#runner.workbookEvent(action);
      const cancel2 = result?.args.at(-1);
      proceed = !result || result.ok && (action.kind === "AfterSave" || cancel2?.t === "boolean" && !cancel2.v);
      return result;
    });
    return proceed && !this.#disposed && revision === this.#revision;
  }
  /** Keep consecutive edits in order while the worker loads. Drop work from a prior
   * document or a disabled project and never feed a macro's own writes back to it. */
  worksheetEvent(action) {
    if (this.#basic || this.options.product !== "excel" || !this.#enabled || this.#disposed || this.#opening || this.#worksheetError || this.options.readOnly() || !this.#runner.acceptsWorksheetEvent(this.#revision, action.kind) || "areas" in action && (!action.areas.length || action.areas.length > 256))
      return;
    if (this.#sheetActions.length >= 64) return;
    this.#sheetActions.push(action);
    this.#drainSheetActions();
  }
  #drainSheetActions() {
    if (!this.#sheetActions.length || this.#busy) return;
    if (!this.#ability.canRun || this.#disposed || this.options.readOnly()) {
      this.#sheetActions = [];
      return;
    }
    const revision = this.#revision;
    void this.#execute(async () => {
      while (this.#sheetActions.length && !this.#disposed && revision === this.#revision) {
        if (this.options.readOnly()) break;
        const result = await this.#runner.worksheetEvent(this.#sheetActions.shift());
        if (result && !result.ok) return result;
      }
    });
  }
  async #execute(work) {
    const project = this.#runnable;
    if (!project || !this.#ability.canRun || this.#disposed) return;
    const revision = this.#revision;
    this.#busy = true;
    let finish;
    this.#idle = new Promise((resolve) => {
      finish = resolve;
    });
    this.refresh();
    try {
      const loaded2 = await this.#runner.load(project, revision);
      if (this.#disposed || this.#revision !== revision) return;
      if (loaded2) {
        const headers = new Map(
          project.runnableModules().map((module) => [
            module.name.toLowerCase(),
            headerLines(vba.splitVbaModuleSource(module.source).header)
          ])
        );
        this.#diagnostics = editorDiagnostics(
          loaded2.diagnostics,
          (name) => headers.get(name.toLowerCase()) ?? 0
        );
      }
      const result = await work();
      if (this.#disposed || revision !== this.#revision) return;
      if (result && !result.ok) this.#sheetActions = [];
      if (result && !result.ok && result.status !== "cancel" && !this.#disposed) {
        const error = result.error;
        const description = error?.description ?? result.message ?? result.status;
        const message = result.status === "compile" ? this.#t("compileError", { description }) : error ? this.#t("runtimeError", { number: error.number, description }) : this.#t("runStopped", { message: description });
        await chunkJRDBDVHA_cjs.alertDialog({ host: this.options.dialogs, title: this.#t("errorTitle"), message });
      }
    } catch (error) {
      this.#sheetActions = [];
      if (revision === this.#revision) this.#notifyError(error);
    } finally {
      this.#busy = false;
      finish();
      this.refresh();
      if (revision === this.#revision) this.#drainSheetActions();
      else this.#sheetActions = [];
    }
  }
  #notifyError(error) {
    if (!this.#disposed)
      this.options.onNotice(
        this.#t("editFailed", { message: error instanceof Error ? error.message : String(error) })
      );
  }
  refresh() {
    const ability = this.#ability;
    const fileName = this.options.fileName();
    if (this.#macros) {
      this.#macros.locale = this.options.locale();
      this.#macros.model = macrosModel(this.#runnable, ability, fileName);
    }
    if (this.#editor) {
      this.#editor.locale = this.options.locale();
      this.#editor.project = editorProject(
        this.#runnable,
        this.options.product,
        ability,
        fileName,
        this.#t,
        this.#diagnostics
      );
      this.#editor.running = this.#busy;
      this.#editor.note = this.#basic ? this.#t("basicReadOnly") : this.options.officeHost ? "" : this.#t("sessionNote");
      this.#editor.immediateDisabledReason = ability.runReason ?? "";
    }
  }
  async save(bytes, options, recovery = false) {
    const project = this.#project;
    const unchanged = { bytes, changed: false, notices: [] };
    if (this.#worksheetError) throw new Error(this.#worksheetError);
    if (!project?.changed || this.#disposed) return unchanged;
    const revision = this.#revision;
    const saved = await vba.saveVbaProject(bytes, project, options);
    if (this.#disposed || revision !== this.#revision)
      throw new Error("The VBA project changed while saving.");
    const extension = saved.extension;
    const formatChanged = saved.notices.some(({ code }) => code === "made-macro-enabled");
    if (!recovery && extension && formatChanged)
      await this.#confirmMacroFormat(extension, revision);
    for (const notice of saved.notices) {
      if (!recovery && notice.code === "signatures-removed")
        this.options.onNotice(this.#t("noticeSignaturesRemoved"));
    }
    return saved;
  }
  /** The core presentation writer applies this project before any encryption. */
  async preparePresentationSave(macroEnabled, recovery, extension = "pptm") {
    return (await this.preparePresentationEdit(macroEnabled, recovery, extension))?.vbaProject;
  }
  async preparePresentationEdit(macroEnabled, recovery, extension = "pptm") {
    const project = this.#project;
    if (!project?.changed || this.#disposed) return void 0;
    const revision = this.#revision;
    if (!macroEnabled && !recovery) await this.#confirmMacroFormat(extension, revision);
    if (!recovery && project.signaturesWillBeRemoved)
      this.options.onNotice(this.#t("noticeSignaturesRemoved"));
    return vba.preparePresentationProject(project);
  }
  async #confirmMacroFormat(extension, revision) {
    if (!this.#allowMacroSave) {
      const keep = await chunkJRDBDVHA_cjs.confirmDialog({
        host: this.options.dialogs.ownerDocument,
        signal: this.#events.signal,
        title: this.#t("saveMacrosTitle"),
        message: this.#t("saveMacrosMessage", { extension }),
        confirmLabel: this.#t("yes"),
        cancelLabel: this.#t("cancel")
      });
      if (this.#disposed || revision !== this.#revision)
        throw new Error("The VBA project changed while saving.");
      if (!keep) throw new DOMException(this.#t("saveCancelled"), "AbortError");
      this.#allowMacroSave = true;
    }
  }
  macroSecurity() {
    this.#showTrust();
    void chunkJRDBDVHA_cjs.alertDialog({
      host: this.options.dialogs,
      title: this.#t("securityTitle"),
      message: this.#t("securityOn")
    });
  }
  dispose() {
    this.#disposed = true;
    this.#basic?.dispose();
    this.#basic = void 0;
    this.#sheetActions = [];
    this.#events.abort();
    this.#runner.dispose();
    this.#clearTrust();
    this.#macros?.remove();
    this.#editor?.debug.reset();
    this.#editor?.remove();
  }
};

exports.VbaDocumentSession = VbaDocumentSession;
