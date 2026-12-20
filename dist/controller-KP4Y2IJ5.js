import { pageNumbers } from './chunk-H26HB43J.js';
import { docToModel, modelToDoc, withBibliographySources } from './chunk-K4FGM2B5.js';
import './chunk-FYS4BTHB.js';
import './chunk-PHLBU5RE.js';
import './chunk-CFP6QF4N.js';
import './chunk-XVNMXENO.js';
import './chunk-JNQGRNCT.js';
import { createCanvasMeasurer } from './chunk-SJPO6FLV.js';
import './chunk-FU4VYB3J.js';
import './chunk-KDY46UHK.js';
import { REFERENCE_LABELS } from './chunk-SQRRQOZ2.js';
import { schema } from './chunk-QGWYIPRI.js';
import { createDialogShell, onDialogDismiss, dialogActions, setDialogOpen } from './chunk-3KBFP3ZH.js';
import { numberInput, labelled, setDisabledReason, dialogButton, checkbox, selectOf, textInput } from './chunk-YWXTCBDD.js';
import './chunk-MYBHPSZO.js';
import './chunk-BIMWSURU.js';
import './chunk-YT74G3VA.js';
import './chunk-AIVGOBMC.js';
import './chunk-KGFONXPF.js';
import { translate } from './chunk-Z7YCQDRB.js';
import './chunk-H5AT22L4.js';
import './chunk-XDXV6CB6.js';
import './chunk-NAKEBNZ7.js';
import './chunk-IQYJ42MR.js';
import './chunk-47WTSTKU.js';
import './chunk-H3QEETLK.js';
import './chunk-TZ2VVY2T.js';
import './chunk-SYGHA7SR.js';
import './chunk-2TCULM42.js';
import './chunk-CKDVQ2AH.js';
import './chunk-U4YVPWTS.js';
import './chunk-TETCYCAV.js';
import './chunk-3XKF7JBA.js';
import './chunk-MZGVOHL4.js';
import './chunk-QHBIZZ3I.js';
import './chunk-7X42NJZ3.js';
import './chunk-4INH5I6K.js';
import './chunk-XGNGEFUC.js';
import './chunk-DHWAV7LQ.js';
import './chunk-MWREP5AP.js';
import './chunk-HN33O5PV.js';
import './chunk-A4IPOXYP.js';
import './chunk-ETPATENI.js';
import './chunk-WC5W64BE.js';
import './chunk-CTSB7KYE.js';
import './chunk-MAEH2HZS.js';
import './chunk-UBTDBINW.js';
import './chunk-CNLG6MPB.js';
import './chunk-LC3J4FK3.js';
import './chunk-5M7LW5LN.js';
import './chunk-BLDJNF5J.js';
import './chunk-442Y4HNT.js';
import './chunk-RC3W3CDI.js';
import './chunk-O2P4IQXC.js';
import { Fragment } from 'prosemirror-model';
import { newControlId, markGenerated, sectionPartsJson, runToInlineNodes, inlineNodeRun } from 'ooxml-core/docx/ui';
import { closeHistory } from 'prosemirror-history';
import { styleCatalogsOf, sectionLayoutJson } from 'ooxml-core/docx';
import { layoutDocumentModel } from 'ooxml-core/docx/layout';

// src/docx/locales/en-references.ts
var enReferences = {
  "references.changed": "The document changed. Reopen this dialog.",
  "references.sourceListUnreadable": "The source list could not be read.",
  "references.citationSourceMissing": "This citation is missing its source.",
  "No index entries found.": "No index entries found.",
  "No table of authorities entries found.": "No table of authorities entries found.",
  "No bibliography sources found.": "No bibliography sources found.",
  "This document has no index to update.": "This document has no index to update.",
  "This document has no table of authorities to update.": "This document has no table of authorities to update.",
  "This document has no bibliography to update.": "This document has no bibliography to update.",
  "Main entry": "Main entry",
  Subentry: "Subentry",
  "Page range bookmark": "Page range bookmark",
  None: "None",
  "Bold page numbers": "Bold page numbers",
  "Italic page numbers": "Italic page numbers",
  Mark: "Mark",
  "Mark All": "Mark All",
  "Enter a main entry": "Enter a main entry",
  "Select text to mark all page references": "Select text to mark all page references",
  Dot: "Dot",
  Dash: "Dash",
  Columns: "Columns",
  "Right-align page numbers": "Right-align page numbers",
  "Tab leader": "Tab leader",
  "Index layout": "Index layout",
  Indented: "Indented",
  "Run-in": "Run-in",
  "Choose between one and four columns": "Choose between one and four columns",
  Cases: "Cases",
  Statutes: "Statutes",
  "Other Authorities": "Other Authorities",
  Treatises: "Treatises",
  Regulations: "Regulations",
  "Constitutional Provisions": "Constitutional Provisions",
  Category: "Category",
  "Long citation": "Long citation",
  "Short citation": "Short citation",
  "Enter a long citation": "Enter a long citation",
  "Use passim": "Use passim",
  "Keep original formatting": "Keep original formatting",
  Pages: "Pages",
  "Suppress author": "Suppress author",
  "Suppress title": "Suppress title",
  "Suppress year": "Suppress year",
  Book: "Book",
  "Book section": "Book section",
  "Journal article": "Journal article",
  "Web page": "Web page",
  Report: "Report",
  Title: "Title",
  "Book title": "Book title",
  "Journal name": "Journal name",
  "Website name": "Website name",
  Publisher: "Publisher",
  City: "City",
  Year: "Year",
  Month: "Month",
  Day: "Day",
  Volume: "Volume",
  Issue: "Issue",
  Edition: "Edition",
  URL: "URL",
  "Standard number": "Standard number",
  Source: "Source",
  "New source": "New source",
  Tag: "Tag",
  "Source type": "Source type",
  "Corporate author": "Corporate author",
  Author: "Author",
  "Last, First; Last, First": "Last, First; Last, First",
  "Remove Source": "Remove Source",
  "Save Source": "Save Source",
  "Select an existing source": "Select an existing source",
  "Enter a title for this source": "Enter a title for this source",
  "Enter a source tag using letters, numbers, periods, hyphens, or underscores": "Enter a source tag using letters, numbers, periods, hyphens, or underscores",
  "A source already uses this tag": "A source already uses this tag",
  "The source list is full": "The source list is full",
  "Add placeholder": "Add placeholder",
  "Placeholder tag": "Placeholder tag",
  "Choose Add placeholder to enter a new tag": "Choose Add placeholder to enter a new tag",
  "Chicago author-date": "Chicago author-date",
  Insert: "Insert",
  "Works Cited": "Works Cited"
};

// src/docx/locales/de-references.ts
var deReferences = {
  "references.changed": "Das Dokument hat sich ge\xE4ndert. \xD6ffnen Sie den Dialog erneut.",
  "references.sourceListUnreadable": "Die Quellenliste konnte nicht gelesen werden.",
  "references.citationSourceMissing": "Die Quelle f\xFCr dieses Zitat fehlt.",
  "No index entries found.": "Keine Indexeintr\xE4ge gefunden.",
  "No table of authorities entries found.": "Keine Rechtsquellen gefunden.",
  "No bibliography sources found.": "Keine Literaturquellen gefunden.",
  "This document has no index to update.": "Dieses Dokument enth\xE4lt keinen Index.",
  "This document has no table of authorities to update.": "Dieses Dokument enth\xE4lt kein Rechtsquellenverzeichnis.",
  "This document has no bibliography to update.": "Dieses Dokument enth\xE4lt kein Literaturverzeichnis.",
  "Main entry": "Haupteintrag",
  Subentry: "Untereintrag",
  "Page range bookmark": "Textmarke f\xFCr Seitenbereich",
  None: "Keine",
  "Bold page numbers": "Seitenzahlen fett",
  "Italic page numbers": "Seitenzahlen kursiv",
  Mark: "Markieren",
  "Mark All": "Alle markieren",
  "Enter a main entry": "Geben Sie einen Haupteintrag ein",
  "Select text to mark all page references": "W\xE4hlen Sie Text f\xFCr alle Seitenverweise aus",
  Dot: "Punkt",
  Dash: "Strich",
  Columns: "Spalten",
  "Right-align page numbers": "Seitenzahlen rechtsb\xFCndig",
  "Tab leader": "F\xFCllzeichen",
  "Index layout": "Indexlayout",
  Indented: "Einger\xFCckt",
  "Run-in": "Fortlaufend",
  "Choose between one and four columns": "W\xE4hlen Sie eine bis vier Spalten",
  Cases: "Gerichtsentscheidungen",
  Statutes: "Gesetze",
  "Other Authorities": "Sonstige Rechtsquellen",
  Treatises: "Abhandlungen",
  Regulations: "Verordnungen",
  "Constitutional Provisions": "Verfassungsbestimmungen",
  Category: "Kategorie",
  "Long citation": "Langzitat",
  "Short citation": "Kurzzitat",
  "Enter a long citation": "Geben Sie ein Langzitat ein",
  "Use passim": "Passim verwenden",
  "Keep original formatting": "Urspr\xFCngliche Formatierung beibehalten",
  Pages: "Seiten",
  "Suppress author": "Autor ausblenden",
  "Suppress title": "Titel ausblenden",
  "Suppress year": "Jahr ausblenden",
  Book: "Buch",
  "Book section": "Buchabschnitt",
  "Journal article": "Zeitschriftenartikel",
  "Web page": "Webseite",
  Report: "Bericht",
  Title: "Titel",
  "Book title": "Buchtitel",
  "Journal name": "Name der Zeitschrift",
  "Website name": "Name der Website",
  Publisher: "Verlag",
  City: "Stadt",
  Year: "Jahr",
  Month: "Monat",
  Day: "Tag",
  Volume: "Band",
  Issue: "Ausgabe",
  Edition: "Auflage",
  URL: "URL",
  "Standard number": "Standardnummer",
  Source: "Quelle",
  "New source": "Neue Quelle",
  Tag: "Kennung",
  "Source type": "Quellentyp",
  "Corporate author": "Organisation als Autor",
  Author: "Autor",
  "Last, First; Last, First": "Nachname, Vorname; Nachname, Vorname",
  "Remove Source": "Quelle entfernen",
  "Save Source": "Quelle speichern",
  "Select an existing source": "W\xE4hlen Sie eine vorhandene Quelle aus",
  "Enter a title for this source": "Geben Sie einen Titel f\xFCr diese Quelle ein",
  "Enter a source tag using letters, numbers, periods, hyphens, or underscores": "Verwenden Sie f\xFCr die Kennung Buchstaben, Ziffern, Punkte, Bindestriche oder Unterstriche",
  "A source already uses this tag": "Diese Kennung wird bereits verwendet",
  "The source list is full": "Die Quellenliste ist voll",
  "Add placeholder": "Platzhalter hinzuf\xFCgen",
  "Placeholder tag": "Platzhalterkennung",
  "Choose Add placeholder to enter a new tag": "W\xE4hlen Sie \u201EPlatzhalter hinzuf\xFCgen\u201C, um eine neue Kennung einzugeben",
  "Chicago author-date": "Chicago Autor-Jahr",
  Insert: "Einf\xFCgen",
  "Works Cited": "Zitierte Werke"
};

// src/docx/locales/fr-references.ts
var frReferences = {
  "references.changed": "Le document a chang\xE9. Rouvrez la bo\xEEte de dialogue.",
  "references.sourceListUnreadable": "La liste des sources est illisible.",
  "references.citationSourceMissing": "La source de cette citation est manquante.",
  "No index entries found.": "Aucune entr\xE9e d\u2019index trouv\xE9e.",
  "No table of authorities entries found.": "Aucune r\xE9f\xE9rence juridique trouv\xE9e.",
  "No bibliography sources found.": "Aucune source bibliographique trouv\xE9e.",
  "This document has no index to update.": "Ce document ne contient aucun index.",
  "This document has no table of authorities to update.": "Ce document ne contient aucune table des r\xE9f\xE9rences juridiques.",
  "This document has no bibliography to update.": "Ce document ne contient aucune bibliographie.",
  "Main entry": "Entr\xE9e principale",
  Subentry: "Sous-entr\xE9e",
  "Page range bookmark": "Signet de la plage de pages",
  None: "Aucun",
  "Bold page numbers": "Num\xE9ros de page en gras",
  "Italic page numbers": "Num\xE9ros de page en italique",
  Mark: "Marquer",
  "Mark All": "Tout marquer",
  "Enter a main entry": "Saisissez une entr\xE9e principale",
  "Select text to mark all page references": "S\xE9lectionnez le texte pour marquer tous les renvois de page",
  Dot: "Point",
  Dash: "Tiret",
  Columns: "Colonnes",
  "Right-align page numbers": "Aligner les num\xE9ros de page \xE0 droite",
  "Tab leader": "Points de suite",
  "Index layout": "Disposition de l\u2019index",
  Indented: "Avec retrait",
  "Run-in": "\xC0 la suite",
  "Choose between one and four columns": "Choisissez entre une et quatre colonnes",
  Cases: "Jurisprudence",
  Statutes: "Lois",
  "Other Authorities": "Autres r\xE9f\xE9rences",
  Treatises: "Trait\xE9s",
  Regulations: "R\xE8glements",
  "Constitutional Provisions": "Dispositions constitutionnelles",
  Category: "Cat\xE9gorie",
  "Long citation": "Citation longue",
  "Short citation": "Citation courte",
  "Enter a long citation": "Saisissez une citation longue",
  "Use passim": "Utiliser passim",
  "Keep original formatting": "Conserver la mise en forme d\u2019origine",
  Pages: "Pages",
  "Suppress author": "Masquer l\u2019auteur",
  "Suppress title": "Masquer le titre",
  "Suppress year": "Masquer l\u2019ann\xE9e",
  Book: "Livre",
  "Book section": "Chapitre de livre",
  "Journal article": "Article de revue",
  "Web page": "Page web",
  Report: "Rapport",
  Title: "Titre",
  "Book title": "Titre du livre",
  "Journal name": "Nom de la revue",
  "Website name": "Nom du site web",
  Publisher: "\xC9diteur",
  City: "Ville",
  Year: "Ann\xE9e",
  Month: "Mois",
  Day: "Jour",
  Volume: "Volume",
  Issue: "Num\xE9ro",
  Edition: "\xC9dition",
  URL: "URL",
  "Standard number": "Num\xE9ro normalis\xE9",
  Source: "Source",
  "New source": "Nouvelle source",
  Tag: "Identifiant",
  "Source type": "Type de source",
  "Corporate author": "Auteur institutionnel",
  Author: "Auteur",
  "Last, First; Last, First": "Nom, pr\xE9nom ; Nom, pr\xE9nom",
  "Remove Source": "Supprimer la source",
  "Save Source": "Enregistrer la source",
  "Select an existing source": "S\xE9lectionnez une source existante",
  "Enter a title for this source": "Saisissez un titre pour cette source",
  "Enter a source tag using letters, numbers, periods, hyphens, or underscores": "Utilisez des lettres, chiffres, points, tirets ou traits de soulignement pour l\u2019identifiant",
  "A source already uses this tag": "Une source utilise d\xE9j\xE0 cet identifiant",
  "The source list is full": "La liste des sources est pleine",
  "Add placeholder": "Ajouter un espace r\xE9serv\xE9",
  "Placeholder tag": "Identifiant de l\u2019espace r\xE9serv\xE9",
  "Choose Add placeholder to enter a new tag": "Choisissez Ajouter un espace r\xE9serv\xE9 pour saisir un nouvel identifiant",
  "Chicago author-date": "Chicago auteur-date",
  Insert: "Ins\xE9rer",
  "Works Cited": "Ouvrages cit\xE9s"
};

// src/docx/locales/es-references.ts
var esReferences = {
  "references.changed": "El documento cambi\xF3. Vuelve a abrir el cuadro de di\xE1logo.",
  "references.sourceListUnreadable": "No se pudo leer la lista de fuentes.",
  "references.citationSourceMissing": "Falta la fuente de esta cita.",
  "No index entries found.": "No se encontraron entradas de \xEDndice.",
  "No table of authorities entries found.": "No se encontraron entradas de autoridades.",
  "No bibliography sources found.": "No se encontraron fuentes bibliogr\xE1ficas.",
  "This document has no index to update.": "Este documento no contiene un \xEDndice.",
  "This document has no table of authorities to update.": "Este documento no contiene una tabla de autoridades.",
  "This document has no bibliography to update.": "Este documento no contiene una bibliograf\xEDa.",
  "Main entry": "Entrada principal",
  Subentry: "Subentrada",
  "Page range bookmark": "Marcador del intervalo de p\xE1ginas",
  None: "Ninguno",
  "Bold page numbers": "N\xFAmeros de p\xE1gina en negrita",
  "Italic page numbers": "N\xFAmeros de p\xE1gina en cursiva",
  Mark: "Marcar",
  "Mark All": "Marcar todo",
  "Enter a main entry": "Escribe una entrada principal",
  "Select text to mark all page references": "Selecciona texto para marcar todas las referencias de p\xE1gina",
  Dot: "Punto",
  Dash: "Guion",
  Columns: "Columnas",
  "Right-align page numbers": "Alinear n\xFAmeros de p\xE1gina a la derecha",
  "Tab leader": "Car\xE1cter de relleno",
  "Index layout": "Dise\xF1o del \xEDndice",
  Indented: "Con sangr\xEDa",
  "Run-in": "En l\xEDnea",
  "Choose between one and four columns": "Elige entre una y cuatro columnas",
  Cases: "Casos",
  Statutes: "Estatutos",
  "Other Authorities": "Otras autoridades",
  Treatises: "Tratados",
  Regulations: "Reglamentos",
  "Constitutional Provisions": "Disposiciones constitucionales",
  Category: "Categor\xEDa",
  "Long citation": "Cita larga",
  "Short citation": "Cita corta",
  "Enter a long citation": "Escribe una cita larga",
  "Use passim": "Usar passim",
  "Keep original formatting": "Mantener el formato original",
  Pages: "P\xE1ginas",
  "Suppress author": "Omitir autor",
  "Suppress title": "Omitir t\xEDtulo",
  "Suppress year": "Omitir a\xF1o",
  Book: "Libro",
  "Book section": "Secci\xF3n de libro",
  "Journal article": "Art\xEDculo de revista",
  "Web page": "P\xE1gina web",
  Report: "Informe",
  Title: "T\xEDtulo",
  "Book title": "T\xEDtulo del libro",
  "Journal name": "Nombre de la revista",
  "Website name": "Nombre del sitio web",
  Publisher: "Editorial",
  City: "Ciudad",
  Year: "A\xF1o",
  Month: "Mes",
  Day: "D\xEDa",
  Volume: "Volumen",
  Issue: "N\xFAmero",
  Edition: "Edici\xF3n",
  URL: "URL",
  "Standard number": "N\xFAmero de norma",
  Source: "Fuente",
  "New source": "Nueva fuente",
  Tag: "Etiqueta",
  "Source type": "Tipo de fuente",
  "Corporate author": "Autor corporativo",
  Author: "Autor",
  "Last, First; Last, First": "Apellido, nombre; Apellido, nombre",
  "Remove Source": "Quitar fuente",
  "Save Source": "Guardar fuente",
  "Select an existing source": "Selecciona una fuente existente",
  "Enter a title for this source": "Escribe un t\xEDtulo para esta fuente",
  "Enter a source tag using letters, numbers, periods, hyphens, or underscores": "Usa letras, n\xFAmeros, puntos, guiones o guiones bajos para la etiqueta",
  "A source already uses this tag": "Una fuente ya usa esta etiqueta",
  "The source list is full": "La lista de fuentes est\xE1 llena",
  "Add placeholder": "Agregar marcador de posici\xF3n",
  "Placeholder tag": "Etiqueta del marcador de posici\xF3n",
  "Choose Add placeholder to enter a new tag": "Elige Agregar marcador de posici\xF3n para escribir una etiqueta nueva",
  "Chicago author-date": "Chicago autor-fecha",
  Insert: "Insertar",
  "Works Cited": "Obras citadas"
};

// src/docx/locales/zh-CN-references.ts
var zhCNReferences = {
  "references.changed": "\u6587\u6863\u5DF2\u66F4\u6539\u3002\u8BF7\u91CD\u65B0\u6253\u5F00\u5BF9\u8BDD\u6846\u3002",
  "references.sourceListUnreadable": "\u65E0\u6CD5\u8BFB\u53D6\u6E90\u5217\u8868\u3002",
  "references.citationSourceMissing": "\u7F3A\u5C11\u6B64\u5F15\u6587\u7684\u6E90\u3002",
  "No index entries found.": "\u627E\u4E0D\u5230\u7D22\u5F15\u9879\u3002",
  "No table of authorities entries found.": "\u627E\u4E0D\u5230\u5F15\u6587\u76EE\u5F55\u9879\u3002",
  "No bibliography sources found.": "\u627E\u4E0D\u5230\u4E66\u76EE\u6E90\u3002",
  "This document has no index to update.": "\u6B64\u6587\u6863\u4E2D\u6CA1\u6709\u53EF\u66F4\u65B0\u7684\u7D22\u5F15\u3002",
  "This document has no table of authorities to update.": "\u6B64\u6587\u6863\u4E2D\u6CA1\u6709\u53EF\u66F4\u65B0\u7684\u5F15\u6587\u76EE\u5F55\u3002",
  "This document has no bibliography to update.": "\u6B64\u6587\u6863\u4E2D\u6CA1\u6709\u53EF\u66F4\u65B0\u7684\u4E66\u76EE\u3002",
  "Main entry": "\u4E3B\u7D22\u5F15\u9879",
  Subentry: "\u6B21\u7D22\u5F15\u9879",
  "Page range bookmark": "\u9875\u7801\u8303\u56F4\u4E66\u7B7E",
  None: "\u65E0",
  "Bold page numbers": "\u9875\u7801\u52A0\u7C97",
  "Italic page numbers": "\u9875\u7801\u503E\u659C",
  Mark: "\u6807\u8BB0",
  "Mark All": "\u5168\u90E8\u6807\u8BB0",
  "Enter a main entry": "\u8F93\u5165\u4E3B\u7D22\u5F15\u9879",
  "Select text to mark all page references": "\u9009\u62E9\u6587\u672C\u4EE5\u6807\u8BB0\u6240\u6709\u9875\u7801\u5F15\u7528",
  Dot: "\u70B9\u7EBF",
  Dash: "\u865A\u7EBF",
  Columns: "\u5217\u6570",
  "Right-align page numbers": "\u9875\u7801\u53F3\u5BF9\u9F50",
  "Tab leader": "\u5236\u8868\u4F4D\u524D\u5BFC\u7B26",
  "Index layout": "\u7D22\u5F15\u5E03\u5C40",
  Indented: "\u7F29\u8FDB\u5F0F",
  "Run-in": "\u8FDE\u7EED\u5F0F",
  "Choose between one and four columns": "\u8BF7\u9009\u62E9\u4E00\u5230\u56DB\u5217",
  Cases: "\u5224\u4F8B",
  Statutes: "\u6CD5\u89C4",
  "Other Authorities": "\u5176\u4ED6\u5F15\u6587",
  Treatises: "\u8BBA\u8457",
  Regulations: "\u6761\u4F8B",
  "Constitutional Provisions": "\u5BAA\u6CD5\u6761\u6587",
  Category: "\u7C7B\u522B",
  "Long citation": "\u957F\u5F15\u6587",
  "Short citation": "\u77ED\u5F15\u6587",
  "Enter a long citation": "\u8F93\u5165\u957F\u5F15\u6587",
  "Use passim": "\u4F7F\u7528 passim",
  "Keep original formatting": "\u4FDD\u7559\u539F\u59CB\u683C\u5F0F",
  Pages: "\u9875\u7801",
  "Suppress author": "\u9690\u85CF\u4F5C\u8005",
  "Suppress title": "\u9690\u85CF\u6807\u9898",
  "Suppress year": "\u9690\u85CF\u5E74\u4EFD",
  Book: "\u4E66\u7C4D",
  "Book section": "\u4E66\u7C4D\u7AE0\u8282",
  "Journal article": "\u671F\u520A\u6587\u7AE0",
  "Web page": "\u7F51\u9875",
  Report: "\u62A5\u544A",
  Title: "\u6807\u9898",
  "Book title": "\u4E66\u540D",
  "Journal name": "\u671F\u520A\u540D\u79F0",
  "Website name": "\u7F51\u7AD9\u540D\u79F0",
  Publisher: "\u51FA\u7248\u793E",
  City: "\u57CE\u5E02",
  Year: "\u5E74",
  Month: "\u6708",
  Day: "\u65E5",
  Volume: "\u5377",
  Issue: "\u671F",
  Edition: "\u7248\u6B21",
  URL: "URL",
  "Standard number": "\u6807\u51C6\u7F16\u53F7",
  Source: "\u6E90",
  "New source": "\u65B0\u5EFA\u6E90",
  Tag: "\u6807\u8BB0",
  "Source type": "\u6E90\u7C7B\u578B",
  "Corporate author": "\u673A\u6784\u4F5C\u8005",
  Author: "\u4F5C\u8005",
  "Last, First; Last, First": "\u59D3, \u540D; \u59D3, \u540D",
  "Remove Source": "\u5220\u9664\u6E90",
  "Save Source": "\u4FDD\u5B58\u6E90",
  "Select an existing source": "\u9009\u62E9\u73B0\u6709\u6E90",
  "Enter a title for this source": "\u8F93\u5165\u6B64\u6E90\u7684\u6807\u9898",
  "Enter a source tag using letters, numbers, periods, hyphens, or underscores": "\u6E90\u6807\u8BB0\u53EF\u4F7F\u7528\u5B57\u6BCD\u3001\u6570\u5B57\u3001\u53E5\u70B9\u3001\u8FDE\u5B57\u7B26\u6216\u4E0B\u5212\u7EBF",
  "A source already uses this tag": "\u5DF2\u6709\u6E90\u4F7F\u7528\u6B64\u6807\u8BB0",
  "The source list is full": "\u6E90\u5217\u8868\u5DF2\u6EE1",
  "Add placeholder": "\u6DFB\u52A0\u5360\u4F4D\u7B26",
  "Placeholder tag": "\u5360\u4F4D\u7B26\u6807\u8BB0",
  "Choose Add placeholder to enter a new tag": "\u9009\u62E9\u201C\u6DFB\u52A0\u5360\u4F4D\u7B26\u201D\u4EE5\u8F93\u5165\u65B0\u6807\u8BB0",
  "Chicago author-date": "\u829D\u52A0\u54E5\u4F5C\u8005-\u65E5\u671F",
  Insert: "\u63D2\u5165",
  "Works Cited": "\u5F15\u7528\u7684\u8457\u4F5C"
};

// src/docx/references/strings.ts
var strings = {
  en: enReferences,
  de: deReferences,
  fr: frReferences,
  es: esReferences,
  "zh-CN": zhCNReferences
}, isReferencesLabel = (key) => Object.hasOwn(enReferences, key);
function referencesText(locale, key) {
  return isReferencesLabel(key) ? strings[locale][key] : translate(locale, key);
}

// raw-css:src/docx/references/dialog.css?raw
var dialog_default = `.dve-references-content {
	display: grid;
	gap: 0.5rem;
	min-width: min(24rem, 66vw);
	max-height: min(55vh, 32rem);
	overflow: auto;
	padding: 0.125rem;
}

.dve-references-content label:not(.dve-dialog-check) {
	display: grid;
	grid-template-columns: 1fr 1fr;
	gap: 0.5rem;
	align-items: center;
}

.dve-references-status:empty {
	display: none;
}
`;

// src/docx/references/dialog.ts
function referencesDialog(core, title) {
  let { loadGeneration, view, locale } = core, initialDoc = view?.state.doc, t = (key) => referencesText(locale, key), frame = core.element.shadowRoot?.querySelector(".dve-frame");
  frame?.querySelector(".dve-references-dialog [data-dismiss]")?.click();
  let element = createDialogShell(t(title), "dve-references-dialog");
  element.setAttribute("close-label", t("Close"));
  let style = document.createElement("style");
  style.textContent = dialog_default;
  let content = document.createElement("div");
  content.className = "dve-references-content";
  let status = document.createElement("p");
  status.setAttribute("role", "status"), status.className = "dve-references-status";
  let close = () => {
    setDialogOpen(element, false), element.remove();
  }, cancel = dialogButton(t("Cancel"));
  return cancel.dataset.dismiss = "", cancel.addEventListener("click", close), onDialogDismiss(element, close), element.append(style, content, status), {
    t,
    content,
    text(label, value = "") {
      let input = textInput();
      return input.maxLength = 512, input.value = value, content.append(labelled(t(label), input)), input;
    },
    select(label, options, value) {
      let input = selectOf(options);
      return value !== void 0 && (input.value = value), content.append(labelled(t(label), input)), {
        input,
        value: () => options.find(([key]) => key === input.value)?.[0]
      };
    },
    check(label, checked = false) {
      let { input, wrapper } = checkbox(t(label));
      return input.checked = checked, content.append(wrapper), input;
    },
    action(label, apply, primary = false) {
      let button = dialogButton(t(label), primary);
      return button.addEventListener("click", () => {
        if (loadGeneration !== core.loadGeneration || view !== core.view || !view?.editable || initialDoc !== view.state.doc) {
          status.textContent = t("references.changed");
          return;
        }
        try {
          apply(), close();
        } catch (error) {
          status.textContent = error instanceof Error ? error.message : String(error);
        }
      }), button;
    },
    show(...buttons) {
      element.append(dialogActions(cancel, ...buttons)), frame?.append(element), setDialogOpen(element, true);
    }
  };
}
function refreshCitationResults(references, tr, model, bibliography) {
  let evaluate = references.citationEvaluator(bibliography), paragraphs = /* @__PURE__ */ new Map();
  for (let block of model.blocks)
    if (block.type === "paragraph") paragraphs.set(block.id, block);
    else
      for (let row of block.rows)
        for (let cell of row)
          for (let paragraph of cell.paragraphs) paragraphs.set(paragraph.id, paragraph);
  let changes = [];
  tr.doc.descendants((node, pos) => {
    if (node.type.name !== "paragraph") return true;
    let paragraph = paragraphs.get(String(node.attrs.id));
    if (!paragraph) return false;
    let updated = references.refreshCitations(paragraph, evaluate);
    return updated !== paragraph && changes.push({
      pos,
      node,
      next: Fragment.fromArray(updated.runs.flatMap((run) => runToInlineNodes(run, schema)))
    }), false;
  });
  for (let { pos, node, next } of changes.reverse()) {
    let first = node.content.findDiffStart(next), last = node.content.findDiffEnd(next);
    if (first !== null && last) {
      let overlap = Math.max(0, first - Math.min(last.a, last.b)), result = next.cut(first, last.b + overlap);
      markGenerated(tr, result).replaceWith(pos + 1 + first, pos + 1 + last.a + overlap, result);
    }
  }
}
function markAllPositions(doc, selected) {
  if (!selected) return [];
  let pattern = selected.replace(/[.*+?^$(){}|[\]\\]/g, "\\$&"), boundary = "[\\p{L}\\p{M}\\p{N}_]", word = new RegExp("(?<!" + boundary + ")" + pattern + "(?!" + boundary + ")", "u"), positions = [], fieldDepth = 0;
  return doc.descendants((paragraph, pos) => {
    if (positions.length >= 1e4) return false;
    if (paragraph.type.name !== "paragraph") return true;
    let chunks = [];
    paragraph.forEach((node) => {
      let run = inlineNodeRun(node);
      run?.fieldChar === "begin" ? fieldDepth++ : run?.fieldChar === "end" && (fieldDepth = Math.max(0, fieldDepth - 1));
      let text = !fieldDepth && !run?.field && node.text;
      chunks.push(text || "\0".repeat(node.nodeSize));
    });
    let match = word.exec(chunks.join(""));
    return match && positions.push(pos + 1 + match.index + match[0].length), false;
  }), positions;
}
function referencePages(model) {
  let { pages } = layoutDocumentModel(model, createCanvasMeasurer()), numbers = pageNumbers(model, pages), fragments = /* @__PURE__ */ new Map(), add = (id, number, end) => {
    let parts = fragments.get(id) ?? [];
    parts.push({ number, end }), fragments.set(id, parts);
  };
  for (let [index, page] of pages.entries()) {
    let number = numbers[index];
    if (number !== void 0) {
      for (let column of page.columns)
        for (let block of column.blocks)
          if (block.kind === "paragraph")
            add(block.blockId, number, block.lines.at(-1)?.sourceEnd ?? 1 / 0);
          else
            for (let row of block.rows)
              if (!row.repeated)
                for (let cell of row.cells)
                  for (let box of cell)
                    add(box.blockId, number, box.lines.at(-1)?.sourceEnd ?? 1 / 0);
    }
  }
  return (id, offset, end) => {
    let parts = fragments.get(id);
    return end || offset === void 0 ? (end ? parts?.at(-1) : parts?.[0])?.number : (parts?.find((part) => offset < part.end) ?? parts?.at(-1))?.number;
  };
}

// src/docx/references/edits.ts
function dispatchReference(view, tr) {
  view.editable && tr.docChanged && view.dispatch(closeHistory(tr).scrollIntoView());
}
function inlineReference(tr, from, to, runs) {
  tr.replaceWith(
    from,
    to,
    runs.flatMap((run) => runToInlineNodes(run, schema))
  );
}
function markEntry(references, view, code, all, format) {
  let tr = view.state.tr, runs = references.referenceFieldRuns(code).map((run) => run.fieldCode ? { ...run, ...format } : run);
  if (!all) inlineReference(tr, tr.selection.to, tr.selection.to, runs);
  else for (let at of markAllPositions(tr.doc, all).reverse()) inlineReference(tr, at, at, runs);
  dispatchReference(view, tr);
}
function bibliographyOf(references, model) {
  let part = model.packageInformation?.bibliography;
  if (!part) return { sources: [], style: "APA" };
  let data = references.readBibliographyXml(part.xml);
  return data && { ...data, ...part.part ? { part: part.part } : {} };
}
function setBibliography(references, tr, model, data) {
  let original = model.packageInformation?.bibliography, xml = references.writeBibliographyXml(data, original?.xml);
  return tr.doc.attrs.bibliographySources !== xml && tr.setDocAttribute("bibliographySources", xml), withBibliographySources(model, xml, original?.part);
}
function changeReferenceTables(references, tr, model, options) {
  let { kind, instruction, empty, bibliography } = options, { $from } = tr.selection, start = $from.index(0), top = tr.doc.maybeChild(start), edit = instruction ? [
    {
      start,
      end: top?.type.name === "paragraph" && top.content.size === 0 ? start : start - 1,
      instruction,
      before: [],
      after: [],
      leader: options.leader
    }
  ] : references.findReferenceTables(model.blocks, kind);
  if (!edit.length) return false;
  let galleryHeading = instruction && kind === "BIBLIOGRAPHY" ? options.heading : void 0, galleryStyles = galleryHeading ? references.bibliographyGalleryStyles(model) : void 0;
  galleryStyles && galleryStyles !== model.paragraphStyles && (model = { ...model, paragraphStyles: galleryStyles }, tr.setDocAttribute("styleCatalogs", styleCatalogsOf(model)));
  let galleryId = galleryHeading ? newControlId(tr.doc) : void 0, newId = () => `ref-${references.createOfficeGuid()}`, ordered = [...edit].sort((a, b) => b.start - a.start), build = (page2) => ordered.map((item) => {
    let paragraphs = references.buildReferenceTable(model, item.instruction, {
      empty,
      locale: options.locale,
      translateCategory: (name) => referencesText(options.locale, name),
      blockIndex: item.start,
      ...page2 ? { page: page2 } : {},
      ...bibliography ? { bibliography } : {},
      ...item.leader ? { leader: item.leader } : {}
    });
    paragraphs[0]?.runs.unshift(...item.before), paragraphs.at(-1)?.runs.push(...item.after), galleryId && galleryHeading && (references.bibliographyGallery(model, galleryId, galleryHeading, paragraphs), item.end >= model.blocks.length - 1 && paragraphs.push({ type: "paragraph", id: "", runs: [] }));
    let first = paragraphs[0], last = paragraphs.at(-1);
    if (!instruction && first && last) {
      if (paragraphs.length === item.end - item.start + 1)
        for (let [index, paragraph] of paragraphs.entries()) {
          let previous = model.blocks[item.start + index];
          previous?.type === "paragraph" && (paragraph.id = previous.id, previous.bookmarks && (paragraph.bookmarks = previous.bookmarks));
        }
      let before = model.blocks[item.start], after = model.blocks[item.end];
      if (before?.type === "paragraph" && first !== last && (first.id = before.id, before.bookmarks && (first.bookmarks = before.bookmarks), before.contentControl)) {
        for (let paragraph of paragraphs.slice(0, -1))
          paragraph.contentControl = before.contentControl;
        after?.type === "paragraph" && after.contentControl && (last.contentControl = after.contentControl);
      }
      after?.type === "paragraph" && (after.runs[0]?.fieldChar === "end" ? Object.assign(last, after, { runs: last.runs }) : (last.id = after.id, after.bookmarks && (last.bookmarks = after.bookmarks)));
    }
    for (let paragraph of paragraphs) paragraph.id || (paragraph.id = newId());
    let section = options.columns && instruction ? references.indexSection(model, item.start, item.end, paragraphs, options.columns, newId) : void 0;
    return {
      ...item,
      paragraphs: section?.paragraphs ?? paragraphs,
      sections: section?.sections
    };
  }), paginate = kind !== "BIBLIOGRAPHY", draft = [...model.blocks], draftSections = model.sections;
  if (paginate)
    for (let item of build(() => "1"))
      draft.splice(item.start, item.end - item.start + 1, ...item.paragraphs), draftSections = item.sections ?? draftSections;
  let page = paginate ? referencePages({
    ...model,
    blocks: draft,
    ...draftSections ? { sections: draftSections } : {}
  }) : void 0, offsets = [];
  tr.doc.forEach((_node, offset) => offsets.push(offset)), offsets.push(tr.doc.content.size);
  for (let item of build(page)) {
    let from = offsets[item.start], to = offsets[item.end + 1];
    if (from === void 0 || to === void 0) continue;
    let content = modelToDoc({ ...model, blocks: item.paragraphs }).content;
    tr.doc.slice(from, to).content.eq(content) || markGenerated(tr, content).replaceWith(from, to, content), item.sections && tr.setDocAttribute("sections", sectionLayoutJson(item.sections)).setDocAttribute(
      "sectionParts",
      sectionPartsJson(item.sections)
    );
  }
  return true;
}
function selectedCitation(references, view) {
  let { $from, $to } = view.state.selection;
  if (!$from.sameParent($to) || $from.parent.type.name !== "paragraph") return;
  let runs = [], offsets = [];
  $from.parent.forEach((node, offset) => {
    let run = inlineNodeRun(node);
    run && (runs.push(run), offsets.push($from.start() + offset));
  }), offsets.push($from.end());
  for (let field of references.citationSpans(runs)) {
    let from = offsets[field.from], to = offsets[field.to + 1];
    if (!field.locked && !field.removed && from !== void 0 && to !== void 0 && from <= $from.pos && $to.pos <= to)
      return { from, to, instruction: field.instr, format: runs[field.runs[0] ?? field.from] };
  }
}
function selectedRunFormat(view) {
  let { from, to, $from } = view.state.selection, run;
  return view.state.doc.nodesBetween(from, Math.max(to, Math.min(from + 1, $from.end())), (node) => (node.isText && !run && (run = inlineNodeRun(node)), run === void 0)), {
    ...run?.bold ? { bold: true } : {},
    ...run?.italic ? { italic: true } : {},
    ...run?.underline ? { underline: true } : {}
  };
}

// src/docx/references/entry-dialogs.ts
function markIndexDialog(dialog, selection, bookmarks, apply) {
  let main = dialog.text("Main entry", selection), subentry = dialog.text("Subentry"), crossReference = dialog.text("Cross-reference"), bookmark = dialog.select("Page range bookmark", [
    ["", dialog.t("None")],
    ...bookmarks.map((name) => [name, name])
  ]), bold = dialog.check("Bold page numbers"), italic = dialog.check("Italic page numbers"), run = (all) => apply(
    {
      main: main.value.trim(),
      subentry: subentry.value.trim(),
      crossReference: crossReference.value.trim(),
      bookmark: bookmark.value() ?? "",
      bold: bold.checked,
      italic: italic.checked
    },
    all
  ), mark = dialog.action("Mark", () => run(false), true), markAll = dialog.action("Mark All", () => run(true)), sync = () => {
    let missingEntry = !main.value.trim();
    setDisabledReason(mark, missingEntry ? dialog.t("Enter a main entry") : void 0), setDisabledReason(
      markAll,
      !selection || missingEntry || bookmark.value() || crossReference.value.trim() ? dialog.t("Select text to mark all page references") : void 0
    );
  };
  dialog.content.addEventListener("input", sync), sync(), dialog.show(markAll, mark);
}
var LEADERS = {
  none: "None",
  dot: "Dot",
  hyphen: "Dash",
  underscore: "Underline"
};
function insertIndexDialog({ INDEX_LEADERS, REFERENCE_LCID }, dialog, locale, apply) {
  let columns = numberInput(1, 4, 1);
  columns.value = "1", dialog.content.append(labelled(dialog.t("Columns"), columns));
  let align = dialog.check("Right-align page numbers", true), leader = dialog.select(
    "Tab leader",
    INDEX_LEADERS.map((key) => [key, dialog.t(LEADERS[key])]),
    "dot"
  ), layout = dialog.select("Index layout", [
    ["indented", dialog.t("Indented")],
    ["runIn", dialog.t("Run-in")]
  ]), languages = new Intl.DisplayNames([locale], { type: "language" }), language = dialog.select(
    "Language",
    Object.keys(REFERENCE_LCID).map((tag) => [tag, languages.of(tag) ?? tag]),
    locale
  );
  align.addEventListener("change", () => {
    setDisabledReason(
      leader.input,
      align.checked ? void 0 : dialog.t("Right-align page numbers")
    );
  }), dialog.show(
    dialog.action(
      "OK",
      () => {
        if (!columns.checkValidity() || !columns.value)
          throw new Error(dialog.t("Choose between one and four columns"));
        apply({
          columns: columns.valueAsNumber,
          runIn: layout.value() === "runIn",
          rightAlign: align.checked,
          leader: leader.value() ?? "dot",
          lcid: REFERENCE_LCID[language.value() ?? locale] ?? 1033
        });
      },
      true
    )
  );
}
function authorityCategory(references, dialog) {
  return dialog.select(
    "Category",
    Array.from({ length: 16 }, (_, index) => {
      let label = references.AUTHORITY_CATEGORIES[index];
      return [String(index + 1), label ? dialog.t(label) : String(index + 1)];
    })
  );
}
function markAuthorityDialog(references, dialog, selection, apply) {
  let long = dialog.text("Long citation", selection), short = dialog.text("Short citation", selection), category = authorityCategory(references, dialog), mark = dialog.action(
    "Mark",
    () => apply(long.value.trim(), short.value.trim() || long.value.trim(), Number(category.value())),
    true
  ), sync = () => {
    setDisabledReason(mark, long.value.trim() ? void 0 : dialog.t("Enter a long citation"));
  };
  long.addEventListener("input", sync), sync(), dialog.show(mark);
}
function authorityDialog(references, dialog, apply) {
  let category = authorityCategory(references, dialog), passim = dialog.check("Use passim", true), keep = dialog.check("Keep original formatting", true);
  dialog.show(
    dialog.action("OK", () => apply(Number(category.value()), passim.checked, keep.checked), true)
  );
}
function citationOptions(dialog, current) {
  let pages = dialog.text("Pages", current?.pages), suppressAuthor = dialog.check("Suppress author", current?.suppressAuthor), suppressTitle = dialog.check("Suppress title", current?.suppressTitle), suppressYear = dialog.check("Suppress year", current?.suppressYear);
  return () => ({
    pages: pages.value.trim(),
    suppressAuthor: suppressAuthor.checked,
    suppressTitle: suppressTitle.checked,
    suppressYear: suppressYear.checked
  });
}

// src/docx/references/source-dialogs.ts
var TYPE_LABELS = [
  "Book",
  "Book section",
  "Journal article",
  "Web page",
  "Report"
], FIELD_LABELS = {
  Title: "Title",
  BookTitle: "Book title",
  JournalName: "Journal name",
  InternetSiteTitle: "Website name",
  Publisher: "Publisher",
  City: "City",
  Year: "Year",
  Month: "Month",
  Day: "Day",
  Volume: "Volume",
  Issue: "Issue",
  Pages: "Pages",
  Edition: "Edition",
  URL: "URL",
  StandardNumber: "Standard number"
}, authorText = (author) => author?.kind === "corporate" ? author.name : (author?.people ?? []).map(
  ({ last, first, middle }) => [last, [first, middle].filter(Boolean).join(" ")].filter(Boolean).join(", ")
).join("; ");
function authorFrom(text, corporate) {
  if (text)
    return corporate ? { kind: "corporate", name: text } : {
      kind: "people",
      people: text.split(";").map((author) => author.trim()).filter(Boolean).map((author) => {
        let comma = author.indexOf(","), words = author.split(/\s+/u), last = comma < 0 ? words.pop() ?? "" : author.slice(0, comma).trim(), [first = "", ...middle] = comma < 0 ? words : author.slice(comma + 1).trim().split(/\s+/u);
        return { first, middle: middle.join(" "), last };
      })
    };
}
var sourceChoices = (data) => data.sources.map((source) => [
  source.tag,
  source.fields.Title ? `${source.fields.Title} (${source.tag})` : source.tag
]);
function checkTag(dialog, tag, data, limit) {
  if (!tag || tag.length > 64 || !/^[\p{L}\p{N}_.-]+$/u.test(tag))
    throw new Error(
      dialog.t("Enter a source tag using letters, numbers, periods, hyphens, or underscores")
    );
  if (data.sources.some((source) => source.tag.toLowerCase() === tag.toLowerCase()))
    throw new Error(dialog.t("A source already uses this tag"));
  if (data.sources.length >= limit) throw new Error(dialog.t("The source list is full"));
}
function manageSourcesDialog({ SOURCE_FIELDS, SOURCE_LIMIT, SOURCE_TYPES }, dialog, data, save) {
  let existing = dialog.select("Source", [["", dialog.t("New source")], ...sourceChoices(data)]), tag = dialog.text("Tag");
  tag.maxLength = 64;
  let types = SOURCE_TYPES.map((kind, index) => [
    kind,
    dialog.t(TYPE_LABELS[index] ?? "Book")
  ]), known = new Set(types.map(([kind]) => kind));
  for (let source of data.sources)
    source.type && !known.has(source.type) && (types.push([source.type, source.type]), known.add(source.type));
  let type = dialog.select("Source type", types), corporate = dialog.check("Corporate author"), author = dialog.text("Author");
  author.placeholder = dialog.t("Last, First; Last, First");
  let fieldInputs = SOURCE_FIELDS.map((field) => ({
    field,
    input: dialog.text(FIELD_LABELS[field])
  })), current = () => data.sources.find((source) => source.tag === existing.value()), remove = dialog.action(
    "Remove Source",
    () => save(data.sources.filter((source) => source !== current()))
  ), sync = () => {
    let source = current();
    tag.value = source?.tag ?? "", tag.readOnly = !!source, type.input.value = source?.type || "Book", corporate.checked = source?.author?.kind === "corporate", author.value = authorText(source?.author);
    for (let { field, input } of fieldInputs) input.value = source?.fields[field] ?? "";
    setDisabledReason(remove, source ? void 0 : dialog.t("Select an existing source"));
  };
  existing.input.addEventListener("change", sync), sync(), dialog.show(
    remove,
    dialog.action(
      "Save Source",
      () => {
        let before = current(), key = tag.value.trim();
        before || checkTag(dialog, key, data, SOURCE_LIMIT);
        let fields = {};
        for (let { field, input } of fieldInputs) {
          let value = input.value.trim();
          value && (fields[field] = value);
        }
        if (!fields.Title) throw new Error(dialog.t("Enter a title for this source"));
        let by = before && author.value === authorText(before.author) && corporate.checked === (before.author?.kind === "corporate") ? before.author : authorFrom(author.value.trim(), corporate.checked), next = {
          tag: key,
          type: type.value() ?? "Book",
          fields,
          ...by ? { author: by } : {}
        };
        save(
          before ? data.sources.map((source) => source === before ? next : source) : [...data.sources, next]
        );
      },
      true
    )
  );
}
function insertCitationDialog({ SOURCE_LIMIT }, dialog, data, insert) {
  let source = dialog.select("Source", [
    ["", dialog.t("Add placeholder")],
    ...sourceChoices(data)
  ]);
  data.sources[0] && (source.input.value = data.sources[0].tag);
  let tag = dialog.text("Placeholder tag");
  tag.maxLength = 64;
  let options = citationOptions(dialog), sync = () => {
    setDisabledReason(
      tag,
      source.value() ? dialog.t("Choose Add placeholder to enter a new tag") : void 0
    );
  };
  source.input.addEventListener("change", sync), sync(), dialog.show(
    dialog.action(
      "Insert",
      () => {
        let existing = source.value();
        if (existing) insert(existing, options());
        else {
          let key = tag.value.trim();
          checkTag(dialog, key, data, SOURCE_LIMIT), insert(key, options(), { tag: key, type: "Book", fields: {}, placeholder: true });
        }
      },
      true
    )
  );
}
function styleDialog(dialog, current, apply) {
  let style = dialog.select(
    "Citation style",
    [
      ["APA", "APA"],
      ["MLA", "MLA"],
      ["Chicago", dialog.t("Chicago author-date")]
    ],
    current ?? "APA"
  );
  dialog.show(dialog.action("OK", () => apply(style.value() ?? "APA"), true));
}

// src/docx/references/controller.ts
var EMPTY = {
  INDEX: "No index entries found.",
  TOA: "No table of authorities entries found.",
  BIBLIOGRAPHY: "No bibliography sources found."
}, MISSING = {
  INDEX: "This document has no index to update.",
  TOA: "This document has no table of authorities to update.",
  BIBLIOGRAPHY: "This document has no bibliography to update."
};
function refreshReferences(references, tr, model, locale) {
  let current = model;
  for (let kind of ["INDEX", "TOA", "BIBLIOGRAPHY"]) {
    let bibliography = kind === "BIBLIOGRAPHY" ? bibliographyOf(references, current) : void 0;
    if (kind === "BIBLIOGRAPHY" && !bibliography) continue;
    let checkpoint = tr.doc;
    changeReferenceTables(references, tr, current, {
      kind,
      locale,
      empty: referencesText(locale, EMPTY[kind]),
      ...bibliography ? { bibliography } : {}
    }), checkpoint !== tr.doc && (current = docToModel(tr.doc, current, checkpoint)), bibliography && refreshCitationResults(references, tr, current, bibliography);
  }
}
function runReferences(references, core, view, command) {
  let {
    REFERENCE_LCID,
    authorityCode,
    authorityEntryCode,
    citationCode,
    citationEvaluator,
    editCitationCode,
    indexCode,
    indexEntryCode,
    readCitation,
    referenceFieldRuns
  } = references, { model, locale } = core, t = (key) => referencesText(locale, key), selection = view.state.selection, text = view.state.doc.textBetween(selection.from, selection.to, `
`).trim(), singleParagraph = selection.$from.sameParent(selection.$to) && selection.$from.parent.type.name === "paragraph", open = () => referencesDialog(core, REFERENCE_LABELS[command]), table = (kind, options = {}) => {
    let tr = view.state.tr;
    changeReferenceTables(references, tr, model, {
      ...options,
      kind,
      locale,
      empty: t(EMPTY[kind])
    }) || core.host.reportError(new Error(t(MISSING[kind]))), dispatchReference(view, tr);
  };
  switch (command) {
    case "markEntry": {
      if (!singleParagraph) break;
      let bookmarks = /* @__PURE__ */ new Set();
      for (let block of model.blocks)
        if (block.type === "paragraph")
          for (let name of block.bookmarks ?? []) bookmarks.add(name);
        else
          for (let row of block.rows)
            for (let cell of row)
              for (let p of cell.paragraphs)
                for (let name of p.bookmarks ?? []) bookmarks.add(name);
      markIndexDialog(
        open(),
        text.slice(0, 512),
        [...bookmarks].slice(0, 1e3),
        (options, all) => markEntry(references, view, indexEntryCode(options), all ? text.slice(0, 512) : void 0)
      );
      return;
    }
    case "markAuthority":
      if (!singleParagraph) break;
      markAuthorityDialog(
        references,
        open(),
        text.slice(0, 512),
        (long, short, category) => markEntry(
          references,
          view,
          authorityEntryCode(long, short, category),
          void 0,
          selectedRunFormat(view)
        )
      );
      return;
    case "insertIndex":
      insertIndexDialog(
        references,
        open(),
        locale,
        (options) => table("INDEX", {
          instruction: indexCode(options),
          leader: options.leader,
          columns: options.columns
        })
      );
      return;
    case "insertAuthority":
      authorityDialog(
        references,
        open(),
        (category, passim, keep) => table("TOA", { instruction: authorityCode(category, passim, keep) })
      );
      return;
    case "updateIndex":
      table("INDEX");
      return;
    case "updateAuthority":
      table("TOA");
      return;
    default: {
      let bibliography = bibliographyOf(references, model);
      if (!bibliography) {
        core.host.reportError(new Error(t("references.sourceListUnreadable")));
        return;
      }
      let syncSources = (data) => {
        let tr = view.state.tr, next = setBibliography(references, tr, core.model, data);
        changeReferenceTables(references, tr, next, {
          kind: "BIBLIOGRAPHY",
          locale,
          empty: t(EMPTY.BIBLIOGRAPHY),
          bibliography: data
        }), refreshCitationResults(references, tr, next, data), dispatchReference(view, tr);
      };
      if (command === "sources")
        manageSourcesDialog(
          references,
          open(),
          bibliography,
          (sources) => syncSources({ ...bibliography, sources })
        );
      else if (command === "style")
        styleDialog(open(), bibliography.style, (style) => syncSources({ ...bibliography, style }));
      else if (command === "bibliography" || command === "worksCited")
        table("BIBLIOGRAPHY", {
          instruction: "BIBLIOGRAPHY",
          heading: t(command === "worksCited" ? "Works Cited" : "Bibliography"),
          bibliography
        });
      else if (command === "updateBibliography") {
        let tr = view.state.tr, found = changeReferenceTables(references, tr, model, {
          kind: "BIBLIOGRAPHY",
          locale,
          empty: t(EMPTY.BIBLIOGRAPHY),
          bibliography
        });
        refreshCitationResults(references, tr, model, bibliography), !found && !tr.docChanged && core.host.reportError(new Error(t(MISSING.BIBLIOGRAPHY))), dispatchReference(view, tr);
      } else if (command === "citation" && singleParagraph)
        insertCitationDialog(references, open(), bibliography, (tag, options, placeholder) => {
          let tr = view.state.tr, data = placeholder ? { ...bibliography, sources: [...bibliography.sources, placeholder] } : bibliography;
          placeholder && setBibliography(references, tr, core.model, data);
          let instruction = citationCode(tag, REFERENCE_LCID[locale] ?? 1033, options), result = citationEvaluator(data)(instruction) ?? "";
          inlineReference(
            tr,
            selection.to,
            selection.to,
            referenceFieldRuns(instruction, [{ text: result }])
          ), dispatchReference(view, tr);
        });
      else if (command === "editCitation") {
        let citation = selectedCitation(references, view), options = citation && readCitation(citation.instruction);
        if (citation && options) {
          let dialog = open(), read = citationOptions(dialog, options);
          dialog.show(
            dialog.action(
              "OK",
              () => {
                let instruction = editCitationCode(citation.instruction, read()), result = instruction && citationEvaluator(bibliography)(instruction);
                if (!instruction || result === void 0)
                  throw new Error(t("references.citationSourceMissing"));
                let tr = view.state.tr;
                inlineReference(
                  tr,
                  citation.from,
                  citation.to,
                  referenceFieldRuns(instruction, [{ ...citation.format, text: result }])
                ), dispatchReference(view, tr);
              },
              true
            )
          );
        } else core.host.reportError(new Error(t("references.selectCitation")));
      } else break;
      return;
    }
  }
  core.host.reportError(new Error(t("references.paragraph")));
}

export { refreshReferences, runReferences };
