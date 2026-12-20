import { allRecipients, selectedRecipients, recipientMatches, recipientText, snapshotRecipients, readRecipientFile } from './chunk-GGAGT6JR.js';
import { createPrintLayoutController, readRecipientDelimiter } from './chunk-5HU3PQQO.js';
import { saveEditorModel } from './chunk-P6JCKCV7.js';
import './chunk-H26HB43J.js';
import { modelToDoc } from './chunk-K4FGM2B5.js';
import './chunk-FYS4BTHB.js';
import './chunk-PHLBU5RE.js';
import './chunk-CFP6QF4N.js';
import './chunk-XVNMXENO.js';
import './chunk-JNQGRNCT.js';
import './chunk-SJPO6FLV.js';
import { runToInlineNodes } from './chunk-FU4VYB3J.js';
import './chunk-KDY46UHK.js';
import { focusView } from './chunk-PZBPXGA7.js';
import { syncMailingsRibbon, mailingsReason } from './chunk-JSYSA4ZH.js';
import './chunk-ZZUX2FBI.js';
import './chunk-QGWYIPRI.js';
import { openMergedDocument } from './chunk-73XQRWYU.js';
import './chunk-LLGB4QNL.js';
import { createDialogShell, onDialogDismiss, setDialogOpen, dialogActions } from './chunk-3KBFP3ZH.js';
import { textInput, labelled, dialogButton, selectOf, checkbox, row, numberInput, fieldset } from './chunk-YWXTCBDD.js';
import './chunk-MYBHPSZO.js';
import './chunk-BIMWSURU.js';
import './chunk-YT74G3VA.js';
import './chunk-AIVGOBMC.js';
import { emit } from './chunk-KGFONXPF.js';
import { translate } from './chunk-Z7YCQDRB.js';
import './chunk-H5AT22L4.js';
import './chunk-XDXV6CB6.js';
import './chunk-NAKEBNZ7.js';
import { localPreference } from './chunk-T6EMGSYR.js';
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
import { deepActiveElement } from './chunk-5M7LW5LN.js';
import './chunk-BLDJNF5J.js';
import './chunk-442Y4HNT.js';
import './chunk-RC3W3CDI.js';
import './chunk-O2P4IQXC.js';
import { checkMailMerge, previewMailMerge, mailMergeWithinWorkLimit, resolveMailMergePrompts, finishMailMerge, mailMergeComparisons, matchMailMergeField, mailMergeAddressFields, loadMailMergeStationery, finishMailMergeIndividually, mailMergeRule, mailMergeField, setMailMergeFieldMapping, mailMergeGreetingLine, mailMergeAddressBlock } from 'ooxml-core/docx/mail-merge';
import { Fragment, Slice } from 'prosemirror-model';
import { closeHistory } from 'prosemirror-history';
import { plainText, saveDocx } from 'ooxml-core/docx';
import { markGenerated } from 'ooxml-core/docx/ui';
import { Selection } from 'prosemirror-state';

// src/docx/mailings/extended-strings.ts
var extendedMailingsTranslations = {
  Envelopes: { de: "Umschl\xE4ge", es: "Sobres", fr: "Enveloppes", "zh-CN": "\u4FE1\u5C01" },
  Labels: { de: "Etiketten", es: "Etiquetas", fr: "\xC9tiquettes", "zh-CN": "\u6807\u7B7E" },
  "New Document": {
    de: "Neues Dokument",
    es: "Nuevo documento",
    fr: "Nouveau document",
    "zh-CN": "\u65B0\u5EFA\u6587\u6863"
  },
  "Create merge template": {
    de: "Seriendruckvorlage erstellen",
    es: "Crear plantilla de combinaci\xF3n",
    fr: "Cr\xE9er le mod\xE8le de fusion",
    "zh-CN": "\u521B\u5EFA\u5408\u5E76\u6A21\u677F"
  },
  "Start with an empty document to set up envelopes or labels.": {
    de: "\xD6ffnen Sie ein leeres Dokument f\xFCr Umschl\xE4ge oder Etiketten.",
    es: "Abre un documento vac\xEDo para configurar sobres o etiquetas.",
    fr: "Ouvrez un document vide pour configurer les enveloppes ou les \xE9tiquettes.",
    "zh-CN": "\u8BF7\u5728\u7A7A\u767D\u6587\u6863\u4E2D\u8BBE\u7F6E\u4FE1\u5C01\u6216\u6807\u7B7E\u3002"
  },
  "The label document could not be created.": {
    de: "Das Etikettendokument konnte nicht erstellt werden.",
    es: "No se pudo crear el documento de etiquetas.",
    fr: "Impossible de cr\xE9er le document d\u2019\xE9tiquettes.",
    "zh-CN": "\u65E0\u6CD5\u521B\u5EFA\u6807\u7B7E\u6587\u6863\u3002"
  },
  "Choose a simple label grid with a small first label.": {
    de: "W\xE4hlen Sie ein einfaches Etikettenraster mit einem kleinen ersten Etikett.",
    es: "Elige una cuadr\xEDcula simple con una primera etiqueta peque\xF1a.",
    fr: "Choisissez une grille simple avec une premi\xE8re \xE9tiquette courte.",
    "zh-CN": "\u8BF7\u9009\u62E9\u7B80\u5355\u7684\u6807\u7B7E\u7F51\u683C\uFF0C\u5E76\u7F29\u77ED\u7B2C\u4E00\u4E2A\u6807\u7B7E\u7684\u5185\u5BB9\u3002"
  },
  "Omit return address": {
    de: "Absenderadresse weglassen",
    es: "Omitir remitente",
    fr: "Omettre l\u2019adresse de l\u2019exp\xE9diteur",
    "zh-CN": "\u7701\u7565\u5BC4\u4EF6\u4EBA\u5730\u5740"
  },
  "Delivery address": {
    de: "Empf\xE4ngeradresse",
    es: "Direcci\xF3n del destinatario",
    fr: "Adresse du destinataire",
    "zh-CN": "\u6536\u4EF6\u4EBA\u5730\u5740"
  },
  "Return address": {
    de: "Absenderadresse",
    es: "Direcci\xF3n del remitente",
    fr: "Adresse de l\u2019exp\xE9diteur",
    "zh-CN": "\u5BC4\u4EF6\u4EBA\u5730\u5740"
  },
  "Envelope size": {
    de: "Umschlaggr\xF6\xDFe",
    es: "Tama\xF1o del sobre",
    fr: "Taille de l\u2019enveloppe",
    "zh-CN": "\u4FE1\u5C01\u5927\u5C0F"
  },
  "Delivery address position": {
    de: "Position der Empf\xE4ngeradresse",
    es: "Posici\xF3n de la direcci\xF3n del destinatario",
    fr: "Position de l\u2019adresse du destinataire",
    "zh-CN": "\u6536\u4EF6\u4EBA\u5730\u5740\u4F4D\u7F6E"
  },
  "Return address position": {
    de: "Position der Absenderadresse",
    es: "Posici\xF3n de la direcci\xF3n del remitente",
    fr: "Position de l\u2019adresse de l\u2019exp\xE9diteur",
    "zh-CN": "\u5BC4\u4EF6\u4EBA\u5730\u5740\u4F4D\u7F6E"
  },
  "From left (inches)": {
    de: "Von links (Zoll)",
    es: "Desde la izquierda (pulgadas)",
    fr: "Depuis la gauche (pouces)",
    "zh-CN": "\u8DDD\u5DE6\u4FA7\uFF08\u82F1\u5BF8\uFF09"
  },
  "From top (inches)": {
    de: "Von oben (Zoll)",
    es: "Desde arriba (pulgadas)",
    fr: "Depuis le haut (pouces)",
    "zh-CN": "\u8DDD\u9876\u90E8\uFF08\u82F1\u5BF8\uFF09"
  },
  "First-page printer tray (optional)": {
    de: "Druckerfach f\xFCr erste Seite (optional)",
    es: "Bandeja para la primera p\xE1gina (opcional)",
    fr: "Bac pour la premi\xE8re page (facultatif)",
    "zh-CN": "\u9996\u9875\u7EB8\u76D2\uFF08\u53EF\u9009\uFF09"
  },
  "Full page of the same label": {
    de: "Ganze Seite desselben Etiketts",
    es: "P\xE1gina completa de la misma etiqueta",
    fr: "Page enti\xE8re de la m\xEAme \xE9tiquette",
    "zh-CN": "\u6574\u9875\u76F8\u540C\u6807\u7B7E"
  },
  "Single label": {
    de: "Einzeletikett",
    es: "Una etiqueta",
    fr: "Une seule \xE9tiquette",
    "zh-CN": "\u5355\u4E2A\u6807\u7B7E"
  },
  "Label row": {
    de: "Etikettenzeile",
    es: "Fila de la etiqueta",
    fr: "Ligne de l\u2019\xE9tiquette",
    "zh-CN": "\u6807\u7B7E\u884C"
  },
  "Label column": {
    de: "Etikettenspalte",
    es: "Columna de la etiqueta",
    fr: "Colonne de l\u2019\xE9tiquette",
    "zh-CN": "\u6807\u7B7E\u5217"
  },
  "Label vendor": {
    de: "Etikettenhersteller",
    es: "Proveedor de etiquetas",
    fr: "Fournisseur d\u2019\xE9tiquettes",
    "zh-CN": "\u6807\u7B7E\u4F9B\u5E94\u5546"
  },
  "Find a product number": {
    de: "Produktnummer suchen",
    es: "Buscar un n\xFAmero de producto",
    fr: "Rechercher un num\xE9ro de produit",
    "zh-CN": "\u67E5\u627E\u4EA7\u54C1\u7F16\u53F7"
  },
  "No matching products": {
    de: "Keine passenden Produkte",
    es: "No hay productos coincidentes",
    fr: "Aucun produit correspondant",
    "zh-CN": "\u6CA1\u6709\u5339\u914D\u7684\u4EA7\u54C1"
  },
  "Product number": {
    de: "Produktnummer",
    es: "N\xFAmero de producto",
    fr: "Num\xE9ro de produit",
    "zh-CN": "\u4EA7\u54C1\u7F16\u53F7"
  },
  "Label text": {
    de: "Etikettentext",
    es: "Texto de la etiqueta",
    fr: "Texte de l\u2019\xE9tiquette",
    "zh-CN": "\u6807\u7B7E\u6587\u672C"
  },
  "Label output": {
    de: "Etikettenausgabe",
    es: "Salida de etiquetas",
    fr: "Sortie des \xE9tiquettes",
    "zh-CN": "\u6807\u7B7E\u8F93\u51FA"
  },
  "Courtesy title": { de: "Anrede", es: "Tratamiento", fr: "Civilit\xE9", "zh-CN": "\u79F0\u8C13" },
  "Middle name": {
    de: "Zweiter Vorname",
    es: "Segundo nombre",
    fr: "Deuxi\xE8me pr\xE9nom",
    "zh-CN": "\u4E2D\u95F4\u540D"
  },
  "Name suffix": {
    de: "Namenszusatz",
    es: "Sufijo del nombre",
    fr: "Suffixe du nom",
    "zh-CN": "\u59D3\u540D\u540E\u7F00"
  },
  Nickname: { de: "Spitzname", es: "Apodo", fr: "Surnom", "zh-CN": "\u6635\u79F0" },
  "Partner courtesy title": {
    de: "Anrede des Partners",
    es: "Tratamiento de la pareja",
    fr: "Civilit\xE9 du partenaire",
    "zh-CN": "\u4F34\u4FA3\u79F0\u8C13"
  },
  "Partner first name": {
    de: "Vorname des Partners",
    es: "Nombre de la pareja",
    fr: "Pr\xE9nom du partenaire",
    "zh-CN": "\u4F34\u4FA3\u540D\u5B57"
  },
  "Partner middle name": {
    de: "Zweiter Vorname des Partners",
    es: "Segundo nombre de la pareja",
    fr: "Deuxi\xE8me pr\xE9nom du partenaire",
    "zh-CN": "\u4F34\u4FA3\u4E2D\u95F4\u540D"
  },
  "Partner last name": {
    de: "Nachname des Partners",
    es: "Apellido de la pareja",
    fr: "Nom du partenaire",
    "zh-CN": "\u4F34\u4FA3\u59D3\u6C0F"
  },
  "Partner nickname": {
    de: "Spitzname des Partners",
    es: "Apodo de la pareja",
    fr: "Surnom du partenaire",
    "zh-CN": "\u4F34\u4FA3\u6635\u79F0"
  },
  "Partner name suffix": {
    de: "Namenszusatz des Partners",
    es: "Sufijo del nombre de la pareja",
    fr: "Suffixe du nom du partenaire",
    "zh-CN": "\u4F34\u4FA3\u59D3\u540D\u540E\u7F00"
  },
  "First and last name": {
    de: "Vor- und Nachname",
    es: "Nombre y apellido",
    fr: "Pr\xE9nom et nom",
    "zh-CN": "\u540D\u548C\u59D3"
  },
  "Title and last name": {
    de: "Anrede und Nachname",
    es: "Tratamiento y apellido",
    fr: "Civilit\xE9 et nom",
    "zh-CN": "\u79F0\u8C13\u548C\u59D3\u6C0F"
  },
  "Omit name": {
    de: "Namen weglassen",
    es: "Omitir el nombre",
    fr: "Omettre le nom",
    "zh-CN": "\u7701\u7565\u59D3\u540D"
  },
  "Recipient name": {
    de: "Empf\xE4ngername",
    es: "Nombre del destinatario",
    fr: "Nom du destinataire",
    "zh-CN": "\u6536\u4EF6\u4EBA\u59D3\u540D"
  },
  "Dear Sir or Madam,": {
    de: "Sehr geehrte Damen und Herren,",
    es: "A quien corresponda:",
    fr: "Madame, Monsieur,",
    "zh-CN": "\u656C\u542F\u8005\uFF1A"
  },
  Punctuation: { de: "Satzzeichen", es: "Puntuaci\xF3n", fr: "Ponctuation", "zh-CN": "\u6807\u70B9" },
  "Greeting for missing names": {
    de: "Gru\xDFformel bei fehlendem Namen",
    es: "Saludo si falta el nombre",
    fr: "Formule sans nom",
    "zh-CN": "\u59D3\u540D\u7F3A\u5931\u65F6\u7684\u95EE\u5019\u8BED"
  },
  "Include company": {
    de: "Firma einschlie\xDFen",
    es: "Incluir empresa",
    fr: "Inclure la soci\xE9t\xE9",
    "zh-CN": "\u5305\u542B\u516C\u53F8"
  },
  "Include postal address": {
    de: "Postanschrift einschlie\xDFen",
    es: "Incluir direcci\xF3n postal",
    fr: "Inclure l\u2019adresse postale",
    "zh-CN": "\u5305\u542B\u90AE\u5BC4\u5730\u5740"
  },
  "Format address for recipient country": {
    de: "Adresse f\xFCr das Empf\xE4ngerland formatieren",
    es: "Dar formato seg\xFAn el pa\xEDs del destinatario",
    fr: "Formater selon le pays du destinataire",
    "zh-CN": "\u6309\u6536\u4EF6\u4EBA\u6240\u5728\u56FD\u5BB6\u6216\u5730\u533A\u8BBE\u7F6E\u5730\u5740\u683C\u5F0F"
  },
  "Always include country": {
    de: "Land immer einschlie\xDFen",
    es: "Incluir siempre el pa\xEDs",
    fr: "Toujours inclure le pays",
    "zh-CN": "\u59CB\u7EC8\u5305\u542B\u56FD\u5BB6\u6216\u5730\u533A"
  },
  "Omit country": {
    de: "Land weglassen",
    es: "Omitir el pa\xEDs",
    fr: "Omettre le pays",
    "zh-CN": "\u7701\u7565\u56FD\u5BB6\u6216\u5730\u533A"
  },
  "Exclude named country": {
    de: "Angegebenes Land auslassen",
    es: "Excluir el pa\xEDs indicado",
    fr: "Exclure le pays indiqu\xE9",
    "zh-CN": "\u6392\u9664\u6307\u5B9A\u56FD\u5BB6\u6216\u5730\u533A"
  },
  "Ask once for this merge": {
    de: "Einmal pro Seriendruck fragen",
    es: "Preguntar una vez en esta combinaci\xF3n",
    fr: "Demander une fois pour cette fusion",
    "zh-CN": "\u672C\u6B21\u5408\u5E76\u4EC5\u8BE2\u95EE\u4E00\u6B21"
  },
  "Email merge is disabled by the host.": {
    de: "Der Host hat den E-Mail-Seriendruck deaktiviert.",
    es: "El anfitri\xF3n desactiv\xF3 la combinaci\xF3n por correo.",
    fr: "L\u2019h\xF4te a d\xE9sactiv\xE9 la fusion par e-mail.",
    "zh-CN": "\u5BBF\u4E3B\u5DF2\u7981\u7528\u7535\u5B50\u90AE\u4EF6\u5408\u5E76\u3002"
  },
  "Select recipients with an email address column.": {
    de: "W\xE4hlen Sie Empf\xE4nger mit einer E-Mail-Adressspalte.",
    es: "Selecciona destinatarios con una columna de correo electr\xF3nico.",
    fr: "S\xE9lectionnez des destinataires avec une colonne d\u2019adresses e-mail.",
    "zh-CN": "\u8BF7\u9009\u62E9\u5305\u542B\u7535\u5B50\u90AE\u4EF6\u5730\u5740\u5217\u7684\u6536\u4EF6\u4EBA\u3002"
  },
  "A host email provider is required for more than five recipients or non-text documents.": {
    de: "F\xFCr mehr als f\xFCnf Empf\xE4nger oder andere Inhalte als Text ist ein E-Mail-Anbieter des Hosts erforderlich.",
    es: "Para m\xE1s de cinco destinatarios o documentos con otros contenidos se requiere un proveedor de correo.",
    fr: "Un prestataire de messagerie est n\xE9cessaire pour plus de cinq destinataires ou des documents non textuels.",
    "zh-CN": "\u8D85\u8FC7\u4E94\u4F4D\u6536\u4EF6\u4EBA\u6216\u4F7F\u7528\u975E\u6587\u672C\u6587\u6863\u65F6\u9700\u8981\u5BBF\u4E3B\u90AE\u4EF6\u670D\u52A1\u3002"
  },
  "Email address column": {
    de: "E-Mail-Adressspalte",
    es: "Columna de correo electr\xF3nico",
    fr: "Colonne d\u2019adresses e-mail",
    "zh-CN": "\u7535\u5B50\u90AE\u4EF6\u5730\u5740\u5217"
  },
  "Plain text": { de: "Nur Text", es: "Texto sin formato", fr: "Texte brut", "zh-CN": "\u7EAF\u6587\u672C" },
  "DOCX attachment": {
    de: "DOCX-Anlage",
    es: "Archivo DOCX adjunto",
    fr: "Pi\xE8ce jointe DOCX",
    "zh-CN": "DOCX \u9644\u4EF6"
  },
  Subject: { de: "Betreff", es: "Asunto", fr: "Objet", "zh-CN": "\u4E3B\u9898" },
  "Email format": {
    de: "E-Mail-Format",
    es: "Formato de correo",
    fr: "Format du message",
    "zh-CN": "\u7535\u5B50\u90AE\u4EF6\u683C\u5F0F"
  },
  "Prepare one draft per recipient in your email app.": {
    de: "Erstellen Sie pro Empf\xE4nger einen Entwurf in Ihrer E-Mail-App.",
    es: "Prepara un borrador por destinatario en tu aplicaci\xF3n de correo.",
    fr: "Pr\xE9parez un brouillon par destinataire dans votre application de messagerie.",
    "zh-CN": "\u5728\u90AE\u4EF6\u5E94\u7528\u4E2D\u4E3A\u6BCF\u4F4D\u6536\u4EF6\u4EBA\u51C6\u5907\u4E00\u5C01\u8349\u7A3F\u3002"
  },
  "Review email merge": {
    de: "E-Mail-Seriendruck pr\xFCfen",
    es: "Revisar la combinaci\xF3n por correo",
    fr: "V\xE9rifier la fusion par e-mail",
    "zh-CN": "\u68C0\u67E5\u7535\u5B50\u90AE\u4EF6\u5408\u5E76"
  },
  "Prepare email drafts": {
    de: "E-Mail-Entw\xFCrfe erstellen",
    es: "Preparar borradores de correo",
    fr: "Pr\xE9parer les brouillons d\u2019e-mail",
    "zh-CN": "\u51C6\u5907\u7535\u5B50\u90AE\u4EF6\u8349\u7A3F"
  },
  "A message is too large for an email draft. Use a host email provider.": {
    de: "Eine Nachricht ist f\xFCr einen E-Mail-Entwurf zu gro\xDF. Verwenden Sie den E-Mail-Anbieter des Hosts.",
    es: "Uno de los mensajes es demasiado grande para un borrador. Usa un proveedor de correo.",
    fr: "Un message est trop volumineux pour un brouillon. Utilisez un prestataire de messagerie.",
    "zh-CN": "\u6709\u90AE\u4EF6\u8FC7\u957F\uFF0C\u65E0\u6CD5\u521B\u5EFA\u8349\u7A3F\u3002\u8BF7\u4F7F\u7528\u5BBF\u4E3B\u90AE\u4EF6\u670D\u52A1\u3002"
  },
  "Open each draft and send it from your email app.": {
    de: "\xD6ffnen und senden Sie jeden Entwurf in Ihrer E-Mail-App.",
    es: "Abre cada borrador y env\xEDalo desde tu aplicaci\xF3n de correo.",
    fr: "Ouvrez chaque brouillon et envoyez-le depuis votre application de messagerie.",
    "zh-CN": "\u9010\u5C01\u6253\u5F00\u8349\u7A3F\u5E76\u5728\u90AE\u4EF6\u5E94\u7528\u4E2D\u53D1\u9001\u3002"
  },
  "Select at most ten recipients for DOCX attachments.": {
    de: "W\xE4hlen Sie f\xFCr DOCX-Anlagen maximal zehn Empf\xE4nger.",
    es: "Selecciona hasta diez destinatarios para adjuntar documentos DOCX.",
    fr: "S\xE9lectionnez au plus dix destinataires pour joindre des DOCX.",
    "zh-CN": "\u53D1\u9001 DOCX \u9644\u4EF6\u65F6\u6700\u591A\u9009\u62E9\u5341\u4F4D\u6536\u4EF6\u4EBA\u3002"
  },
  "Send the merged messages through the host email provider?": {
    de: "Seriennachrichten \xFCber den E-Mail-Anbieter des Hosts senden?",
    es: "\xBFEnviar los mensajes combinados mediante el proveedor de correo?",
    fr: "Envoyer les messages fusionn\xE9s via le prestataire de messagerie ?",
    "zh-CN": "\u901A\u8FC7\u5BBF\u4E3B\u90AE\u4EF6\u670D\u52A1\u53D1\u9001\u5408\u5E76\u540E\u7684\u90AE\u4EF6\u5417\uFF1F"
  },
  "Send messages": {
    de: "Nachrichten senden",
    es: "Enviar mensajes",
    fr: "Envoyer les messages",
    "zh-CN": "\u53D1\u9001\u90AE\u4EF6"
  },
  "A recipient has a missing or invalid email address.": {
    de: "Eine Empf\xE4ngeradresse fehlt oder ist ung\xFCltig.",
    es: "Falta una direcci\xF3n de correo o no es v\xE1lida.",
    fr: "Une adresse e-mail est manquante ou non valide.",
    "zh-CN": "\u6709\u6536\u4EF6\u4EBA\u7684\u7535\u5B50\u90AE\u4EF6\u5730\u5740\u7F3A\u5931\u6216\u65E0\u6548\u3002"
  },
  "An email merge cannot advance to another recipient.": {
    de: "Ein E-Mail-Seriendruck kann nicht zum n\xE4chsten Empf\xE4nger wechseln.",
    es: "Una combinaci\xF3n por correo no puede avanzar a otro destinatario.",
    fr: "Une fusion par e-mail ne peut pas passer \xE0 un autre destinataire.",
    "zh-CN": "\u7535\u5B50\u90AE\u4EF6\u5408\u5E76\u4E0D\u80FD\u8DF3\u8F6C\u5230\u53E6\u4E00\u4F4D\u6536\u4EF6\u4EBA\u3002"
  },
  "Messages accepted by the provider": {
    de: "Vom Anbieter angenommene Nachrichten",
    es: "Mensajes aceptados por el proveedor",
    fr: "Messages accept\xE9s par le prestataire",
    "zh-CN": "\u90AE\u4EF6\u670D\u52A1\u5DF2\u63A5\u53D7\u7684\u90AE\u4EF6"
  },
  "Email delivery stopped. Check with your provider before retrying.": {
    de: "Der Versand wurde abgebrochen. Pr\xFCfen Sie den Status beim Anbieter, bevor Sie es erneut versuchen.",
    es: "Se detuvo el env\xEDo. Consulta al proveedor antes de reintentar.",
    fr: "L\u2019envoi s\u2019est arr\xEAt\xE9. V\xE9rifiez aupr\xE8s du prestataire avant de r\xE9essayer.",
    "zh-CN": "\u7535\u5B50\u90AE\u4EF6\u53D1\u9001\u5DF2\u505C\u6B62\u3002\u8BF7\u8054\u7CFB\u90AE\u4EF6\u670D\u52A1\u786E\u8BA4\u540E\u518D\u8BD5\u3002"
  }
};

// src/docx/mailings/label-strings.ts
var labelDetailsTranslations = {
  "New Label...": {
    de: "Neues Etikett...",
    es: "Nueva etiqueta...",
    fr: "Nouvelle \xE9tiquette...",
    "zh-CN": "\u65B0\u5EFA\u6807\u7B7E..."
  },
  "Details...": { de: "Details...", es: "Detalles...", fr: "D\xE9tails...", "zh-CN": "\u8BE6\u7EC6\u4FE1\u606F..." },
  "Label Details": {
    de: "Etikettendetails",
    es: "Detalles de la etiqueta",
    fr: "D\xE9tails de l\u2019\xE9tiquette",
    "zh-CN": "\u6807\u7B7E\u8BE6\u7EC6\u4FE1\u606F"
  },
  "Delete label": {
    de: "Etikett l\xF6schen",
    es: "Eliminar etiqueta",
    fr: "Supprimer l\u2019\xE9tiquette",
    "zh-CN": "\u5220\u9664\u6807\u7B7E"
  },
  "Custom labels": {
    de: "Benutzerdefinierte Etiketten",
    es: "Etiquetas personalizadas",
    fr: "\xC9tiquettes personnalis\xE9es",
    "zh-CN": "\u81EA\u5B9A\u4E49\u6807\u7B7E"
  },
  "Label name": {
    de: "Etikettenname",
    es: "Nombre de etiqueta",
    fr: "Nom de l\u2019\xE9tiquette",
    "zh-CN": "\u6807\u7B7E\u540D\u79F0"
  },
  "Top margin": {
    de: "Oberer Rand",
    es: "Margen superior",
    fr: "Marge sup\xE9rieure",
    "zh-CN": "\u4E0A\u8FB9\u8DDD"
  },
  "Side margin": {
    de: "Seitenrand",
    es: "Margen lateral",
    fr: "Marge lat\xE9rale",
    "zh-CN": "\u4FA7\u8FB9\u8DDD"
  },
  "Vertical pitch": {
    de: "Vertikaler Abstand",
    es: "Espaciado vertical",
    fr: "Pas vertical",
    "zh-CN": "\u5782\u76F4\u95F4\u8DDD"
  },
  "Horizontal pitch": {
    de: "Horizontaler Abstand",
    es: "Espaciado horizontal",
    fr: "Pas horizontal",
    "zh-CN": "\u6C34\u5E73\u95F4\u8DDD"
  },
  "Label height": {
    de: "Etikettenh\xF6he",
    es: "Alto de etiqueta",
    fr: "Hauteur de l\u2019\xE9tiquette",
    "zh-CN": "\u6807\u7B7E\u9AD8\u5EA6"
  },
  "Label width": {
    de: "Etikettenbreite",
    es: "Ancho de etiqueta",
    fr: "Largeur de l\u2019\xE9tiquette",
    "zh-CN": "\u6807\u7B7E\u5BBD\u5EA6"
  },
  "Number across": {
    de: "Anzahl horizontal",
    es: "N\xFAmero horizontal",
    fr: "Nombre horizontal",
    "zh-CN": "\u6A2A\u5411\u6807\u7B7E\u6570"
  },
  "Number down": {
    de: "Anzahl vertikal",
    es: "N\xFAmero vertical",
    fr: "Nombre vertical",
    "zh-CN": "\u7EB5\u5411\u6807\u7B7E\u6570"
  },
  "Page size": {
    de: "Seitenformat",
    es: "Tama\xF1o de p\xE1gina",
    fr: "Format de page",
    "zh-CN": "\u9875\u9762\u5927\u5C0F"
  },
  "Page width": {
    de: "Seitenbreite",
    es: "Ancho de p\xE1gina",
    fr: "Largeur de page",
    "zh-CN": "\u9875\u9762\u5BBD\u5EA6"
  },
  "Page height": {
    de: "Seitenh\xF6he",
    es: "Alto de p\xE1gina",
    fr: "Hauteur de page",
    "zh-CN": "\u9875\u9762\u9AD8\u5EA6"
  },
  "Custom size": {
    de: "Benutzerdefiniertes Format",
    es: "Tama\xF1o personalizado",
    fr: "Format personnalis\xE9",
    "zh-CN": "\u81EA\u5B9A\u4E49\u5927\u5C0F"
  },
  Letter: { de: "Letter", es: "Carta", fr: "Lettre US", "zh-CN": "Letter" },
  Legal: { de: "Legal", es: "Oficio", fr: "L\xE9gal US", "zh-CN": "Legal" },
  A4: { de: "A4", es: "A4", fr: "A4", "zh-CN": "A4" },
  A5: { de: "A5", es: "A5", fr: "A5", "zh-CN": "A5" },
  in: { de: "Zoll", es: "pulg.", fr: "po", "zh-CN": "\u82F1\u5BF8" },
  cm: { de: "cm", es: "cm", fr: "cm", "zh-CN": "\u5398\u7C73" },
  Width: { de: "Breite", es: "Ancho", fr: "Largeur", "zh-CN": "\u5BBD\u5EA6" },
  Height: { de: "H\xF6he", es: "Alto", fr: "Hauteur", "zh-CN": "\u9AD8\u5EA6" },
  "Label preview": {
    de: "Etikettenvorschau",
    es: "Vista previa de la etiqueta",
    fr: "Aper\xE7u de l\u2019\xE9tiquette",
    "zh-CN": "\u6807\u7B7E\u9884\u89C8"
  },
  "Catalogue labels cannot be changed. Choose New Label to start a custom label from this one.": {
    de: "Katalogetiketten k\xF6nnen nicht ge\xE4ndert werden. W\xE4hlen Sie \u201ENeues Etikett\u201C, um davon ausgehend ein eigenes Etikett zu erstellen.",
    es: "Las etiquetas del cat\xE1logo no se pueden cambiar. Elige Nueva etiqueta para crear una personalizada a partir de esta.",
    fr: "Les \xE9tiquettes du catalogue ne peuvent pas \xEAtre modifi\xE9es. Choisissez Nouvelle \xE9tiquette pour en cr\xE9er une personnalis\xE9e \xE0 partir de celle-ci.",
    "zh-CN": "\u76EE\u5F55\u4E2D\u7684\u6807\u7B7E\u65E0\u6CD5\u66F4\u6539\u3002\u9009\u62E9\u201C\u65B0\u5EFA\u6807\u7B7E\u201D\u4EE5\u57FA\u4E8E\u6B64\u6807\u7B7E\u521B\u5EFA\u81EA\u5B9A\u4E49\u6807\u7B7E\u3002"
  },
  "Type a label name.": {
    de: "Geben Sie einen Etikettennamen ein.",
    es: "Escribe un nombre de etiqueta.",
    fr: "Tapez un nom d\u2019\xE9tiquette.",
    "zh-CN": "\u8BF7\u8F93\u5165\u6807\u7B7E\u540D\u79F0\u3002"
  },
  "A custom label with this name already exists.": {
    de: "Ein benutzerdefiniertes Etikett mit diesem Namen ist bereits vorhanden.",
    es: "Ya existe una etiqueta personalizada con este nombre.",
    fr: "Une \xE9tiquette personnalis\xE9e portant ce nom existe d\xE9j\xE0.",
    "zh-CN": "\u5DF2\u5B58\u5728\u540C\u540D\u7684\u81EA\u5B9A\u4E49\u6807\u7B7E\u3002"
  },
  "Type a number of zero or more for every measurement.": {
    de: "Geben Sie f\xFCr jedes Ma\xDF eine Zahl von null oder gr\xF6\xDFer ein.",
    es: "Escribe un n\xFAmero igual o mayor que cero en cada medida.",
    fr: "Tapez un nombre sup\xE9rieur ou \xE9gal \xE0 z\xE9ro pour chaque mesure.",
    "zh-CN": "\u8BF7\u4E3A\u6BCF\u4E2A\u5C3A\u5BF8\u8F93\u5165\u5927\u4E8E\u6216\u7B49\u4E8E\u96F6\u7684\u6570\u5B57\u3002"
  },
  "The number across must be a whole number from 1 to 15.": {
    de: "Die Anzahl horizontal muss eine ganze Zahl von 1 bis 15 sein.",
    es: "El n\xFAmero horizontal debe ser un entero entre 1 y 15.",
    fr: "Le nombre horizontal doit \xEAtre un entier compris entre 1 et 15.",
    "zh-CN": "\u6A2A\u5411\u6807\u7B7E\u6570\u5FC5\u987B\u662F 1 \u5230 15 \u4E4B\u95F4\u7684\u6574\u6570\u3002"
  },
  "The number down must be a whole number from 1 to 50.": {
    de: "Die Anzahl vertikal muss eine ganze Zahl von 1 bis 50 sein.",
    es: "El n\xFAmero vertical debe ser un entero entre 1 y 50.",
    fr: "Le nombre vertical doit \xEAtre un entier compris entre 1 et 50.",
    "zh-CN": "\u7EB5\u5411\u6807\u7B7E\u6570\u5FC5\u987B\u662F 1 \u5230 50 \u4E4B\u95F4\u7684\u6574\u6570\u3002"
  },
  "The label height and width must be greater than zero.": {
    de: "H\xF6he und Breite des Etiketts m\xFCssen gr\xF6\xDFer als null sein.",
    es: "El alto y el ancho de la etiqueta deben ser mayores que cero.",
    fr: "La hauteur et la largeur de l\u2019\xE9tiquette doivent \xEAtre sup\xE9rieures \xE0 z\xE9ro.",
    "zh-CN": "\u6807\u7B7E\u9AD8\u5EA6\u548C\u5BBD\u5EA6\u5FC5\u987B\u5927\u4E8E\u96F6\u3002"
  },
  "The page width and height must be greater than zero and at most 22 inches (55.88 cm).": {
    de: "Seitenbreite und -h\xF6he m\xFCssen gr\xF6\xDFer als null und h\xF6chstens 22 Zoll (55,88 cm) sein.",
    es: "El ancho y el alto de p\xE1gina deben ser mayores que cero y como m\xE1ximo 22 pulgadas (55,88 cm).",
    fr: "La largeur et la hauteur de page doivent \xEAtre sup\xE9rieures \xE0 z\xE9ro et d\u2019au plus 22 pouces (55,88 cm).",
    "zh-CN": "\u9875\u9762\u5BBD\u5EA6\u548C\u9AD8\u5EA6\u5FC5\u987B\u5927\u4E8E\u96F6\u4E14\u4E0D\u8D85\u8FC7 22 \u82F1\u5BF8\uFF0855.88 \u5398\u7C73\uFF09\u3002"
  },
  "The horizontal pitch must be at least the label width, and the vertical pitch at least the label height.": {
    de: "Der horizontale Abstand muss mindestens der Etikettenbreite und der vertikale Abstand mindestens der Etikettenh\xF6he entsprechen.",
    es: "El espaciado horizontal debe ser al menos el ancho de la etiqueta, y el vertical al menos su alto.",
    fr: "Le pas horizontal doit \xEAtre au moins \xE9gal \xE0 la largeur de l\u2019\xE9tiquette, et le pas vertical \xE0 sa hauteur.",
    "zh-CN": "\u6C34\u5E73\u95F4\u8DDD\u4E0D\u80FD\u5C0F\u4E8E\u6807\u7B7E\u5BBD\u5EA6\uFF0C\u5782\u76F4\u95F4\u8DDD\u4E0D\u80FD\u5C0F\u4E8E\u6807\u7B7E\u9AD8\u5EA6\u3002"
  },
  "The margins, label size and number across or down values produce a page that is larger than the label page size.": {
    de: "R\xE4nder, Etikettengr\xF6\xDFe und Anzahl horizontal oder vertikal ergeben eine Seite, die gr\xF6\xDFer als das Seitenformat der Etiketten ist.",
    es: "Los m\xE1rgenes, el tama\xF1o de la etiqueta y el n\xFAmero horizontal o vertical producen una p\xE1gina mayor que el tama\xF1o de p\xE1gina de las etiquetas.",
    fr: "Les marges, la taille d\u2019\xE9tiquette et le nombre horizontal ou vertical produisent une page plus grande que le format de page des \xE9tiquettes.",
    "zh-CN": "\u8FB9\u8DDD\u3001\u6807\u7B7E\u5927\u5C0F\u4EE5\u53CA\u6A2A\u5411\u6216\u7EB5\u5411\u6807\u7B7E\u6570\u6240\u9700\u7684\u9875\u9762\u5927\u4E8E\u6807\u7B7E\u9875\u9762\u5927\u5C0F\u3002"
  }
};

// src/docx/mailings/strings.ts
var translations = {
  ...extendedMailingsTranslations,
  ...labelDetailsTranslations,
  Letters: { de: "Briefe", es: "Cartas", fr: "Lettres", "zh-CN": "\u4FE1\u51FD" },
  Directory: { de: "Verzeichnis", es: "Directorio", fr: "R\xE9pertoire", "zh-CN": "\u76EE\u5F55" },
  "Normal Word Document": {
    de: "Normales Word-Dokument",
    es: "Documento normal de Word",
    fr: "Document Word normal",
    "zh-CN": "\u666E\u901A Word \u6587\u6863"
  },
  "Choose a CSV, TSV, or XLSX file": {
    de: "CSV-, TSV- oder XLSX-Datei ausw\xE4hlen",
    es: "Elegir un archivo CSV, TSV o XLSX",
    fr: "Choisir un fichier CSV, TSV ou XLSX",
    "zh-CN": "\u9009\u62E9 CSV\u3001TSV \u6216 XLSX \u6587\u4EF6"
  },
  "Use host recipients": {
    de: "Empf\xE4nger vom Host verwenden",
    es: "Usar los destinatarios de la aplicaci\xF3n",
    fr: "Utiliser les destinataires de l\u2019application h\xF4te",
    "zh-CN": "\u4F7F\u7528\u5BBF\u4E3B\u63D0\u4F9B\u7684\u6536\u4EF6\u4EBA"
  },
  "The host has not registered a recipient provider.": {
    de: "Der Host hat keinen Empf\xE4ngeranbieter registriert.",
    es: "La aplicaci\xF3n no ha registrado un proveedor de destinatarios.",
    fr: "L\u2019application h\xF4te n\u2019a pas enregistr\xE9 de fournisseur de destinataires.",
    "zh-CN": "\u5BBF\u4E3B\u672A\u6CE8\u518C\u6536\u4EF6\u4EBA\u63D0\u4F9B\u7A0B\u5E8F\u3002"
  },
  "The recipient source could not be read. Use at most 100,000 rows, 255 columns and a 32 MiB file (20 MiB for a workbook).": {
    de: "Die Empf\xE4ngerquelle konnte nicht gelesen werden. Verwenden Sie h\xF6chstens 100.000 Zeilen, 255 Spalten und eine 32-MiB-Datei (20 MiB bei einer Arbeitsmappe).",
    es: "No se pudo leer el origen. Usa hasta 100.000 filas, 255 columnas y un archivo de 32 MiB (20 MiB si es un libro).",
    fr: "Impossible de lire la source. Utilisez au plus 100 000 lignes, 255 colonnes et un fichier de 32 Mio (20 Mio pour un classeur).",
    "zh-CN": "\u65E0\u6CD5\u8BFB\u53D6\u6536\u4EF6\u4EBA\u6570\u636E\u6E90\u3002\u8BF7\u4F7F\u7528\u6700\u591A 100,000 \u884C\u3001255 \u5217\u4E14\u4E0D\u8D85\u8FC7 32 MiB \u7684\u6587\u4EF6\uFF08\u5DE5\u4F5C\u7C3F\u4E0D\u8D85\u8FC7 20 MiB\uFF09\u3002"
  },
  "Filter recipients": {
    de: "Empf\xE4nger filtern",
    es: "Filtrar destinatarios",
    fr: "Filtrer les destinataires",
    "zh-CN": "\u7B5B\u9009\u6536\u4EF6\u4EBA"
  },
  "Filter column": {
    de: "Filterspalte",
    es: "Columna de filtro",
    fr: "Colonne de filtrage",
    "zh-CN": "\u7B5B\u9009\u5217"
  },
  "Sort by": { de: "Sortieren nach", es: "Ordenar por", fr: "Trier par", "zh-CN": "\u6392\u5E8F\u4F9D\u636E" },
  Descending: { de: "Absteigend", es: "Descendente", fr: "D\xE9croissant", "zh-CN": "\u964D\u5E8F" },
  "All columns": {
    de: "Alle Spalten",
    es: "Todas las columnas",
    fr: "Toutes les colonnes",
    "zh-CN": "\u6240\u6709\u5217"
  },
  "Source order": {
    de: "Quellreihenfolge",
    es: "Orden de origen",
    fr: "Ordre de la source",
    "zh-CN": "\u6E90\u6570\u636E\u987A\u5E8F"
  },
  Include: { de: "Einbeziehen", es: "Incluir", fr: "Inclure", "zh-CN": "\u5305\u542B" },
  Record: { de: "Datensatz", es: "Registro", fr: "Enregistrement", "zh-CN": "\u8BB0\u5F55" },
  Previous: { de: "Zur\xFCck", es: "Anterior", fr: "Pr\xE9c\xE9dent", "zh-CN": "\u4E0A\u4E00\u9875" },
  Next: { de: "Weiter", es: "Siguiente", fr: "Suivant", "zh-CN": "\u4E0B\u4E00\u9875" },
  "Merge field": {
    de: "Seriendruckfeld",
    es: "Campo de combinaci\xF3n",
    fr: "Champ de fusion",
    "zh-CN": "\u5408\u5E76\u57DF"
  },
  Unmatched: { de: "Nicht zugeordnet", es: "Sin asignar", fr: "Non associ\xE9", "zh-CN": "\u672A\u5339\u914D" },
  "First name": { de: "Vorname", es: "Nombre", fr: "Pr\xE9nom", "zh-CN": "\u540D\u5B57" },
  "Last name": { de: "Nachname", es: "Apellido", fr: "Nom de famille", "zh-CN": "\u59D3\u6C0F" },
  Company: { de: "Firma", es: "Empresa", fr: "Soci\xE9t\xE9", "zh-CN": "\u516C\u53F8" },
  "Address line 1": {
    de: "Adresszeile 1",
    es: "Direcci\xF3n 1",
    fr: "Adresse ligne 1",
    "zh-CN": "\u5730\u5740\u7B2C 1 \u884C"
  },
  "Address line 2": {
    de: "Adresszeile 2",
    es: "Direcci\xF3n 2",
    fr: "Adresse ligne 2",
    "zh-CN": "\u5730\u5740\u7B2C 2 \u884C"
  },
  City: { de: "Ort", es: "Ciudad", fr: "Ville", "zh-CN": "\u57CE\u5E02" },
  "State or province": {
    de: "Bundesland oder Provinz",
    es: "Estado o provincia",
    fr: "\xC9tat ou province",
    "zh-CN": "\u7701\u6216\u5DDE"
  },
  "Postal code": {
    de: "Postleitzahl",
    es: "C\xF3digo postal",
    fr: "Code postal",
    "zh-CN": "\u90AE\u653F\u7F16\u7801"
  },
  "Country or region": {
    de: "Land oder Region",
    es: "Pa\xEDs o regi\xF3n",
    fr: "Pays ou r\xE9gion",
    "zh-CN": "\u56FD\u5BB6\u6216\u5730\u533A"
  },
  "Match a name or address column first.": {
    de: "Ordnen Sie zuerst eine Namens- oder Adressspalte zu.",
    es: "Asigna primero una columna de nombre o direcci\xF3n.",
    fr: "Associez d\u2019abord une colonne de nom ou d\u2019adresse.",
    "zh-CN": "\u8BF7\u5148\u5339\u914D\u59D3\u540D\u6216\u5730\u5740\u5217\u3002"
  },
  Greeting: { de: "Anrede", es: "Saludo", fr: "Formule d\u2019appel", "zh-CN": "\u95EE\u5019\u8BED" },
  Dear: { de: "Guten Tag", es: "Estimado/a", fr: "Bonjour", "zh-CN": "\u60A8\u597D" },
  Rule: { de: "Regel", es: "Regla", fr: "R\xE8gle", "zh-CN": "\u89C4\u5219" },
  Comparison: { de: "Vergleich", es: "Comparaci\xF3n", fr: "Comparaison", "zh-CN": "\u6BD4\u8F83\u65B9\u5F0F" },
  "Compare with": { de: "Vergleichswert", es: "Comparar con", fr: "Comparer \xE0", "zh-CN": "\u6BD4\u8F83\u503C" },
  "Then insert": {
    de: "Dann einf\xFCgen",
    es: "Entonces insertar",
    fr: "Ins\xE9rer si vrai",
    "zh-CN": "\u6761\u4EF6\u4E3A\u771F\u65F6\u63D2\u5165"
  },
  "Otherwise insert": {
    de: "Sonst einf\xFCgen",
    es: "Si no, insertar",
    fr: "Ins\xE9rer si faux",
    "zh-CN": "\u5426\u5219\u63D2\u5165"
  },
  Bookmark: { de: "Textmarke", es: "Marcador", fr: "Signet", "zh-CN": "\u4E66\u7B7E" },
  Prompt: { de: "Eingabeaufforderung", es: "Pregunta", fr: "Invite", "zh-CN": "\u63D0\u793A" },
  "Default answer": {
    de: "Standardantwort",
    es: "Respuesta predeterminada",
    fr: "R\xE9ponse par d\xE9faut",
    "zh-CN": "\u9ED8\u8BA4\u7B54\u6848"
  },
  "Insert default answer (REF)": {
    de: "Standardantwort einf\xFCgen (REF)",
    es: "Insertar respuesta predeterminada (REF)",
    fr: "Ins\xE9rer la r\xE9ponse par d\xE9faut (REF)",
    "zh-CN": "\u63D2\u5165\u9ED8\u8BA4\u7B54\u6848 (REF)"
  },
  "Rule prompts use the default answer during merge.": {
    de: "Beim Seriendruck wird die Standardantwort verwendet.",
    es: "Durante la combinaci\xF3n se usa la respuesta predeterminada.",
    fr: "La fusion utilise la r\xE9ponse par d\xE9faut.",
    "zh-CN": "\u5408\u5E76\u65F6\u4F7F\u7528\u9ED8\u8BA4\u7B54\u6848\u3002"
  },
  "Select recipients before adding a comparison rule.": {
    de: "W\xE4hlen Sie vor einer Vergleichsregel Empf\xE4nger aus.",
    es: "Selecciona destinatarios antes de a\xF1adir una regla de comparaci\xF3n.",
    fr: "S\xE9lectionnez des destinataires avant d\u2019ajouter une r\xE8gle de comparaison.",
    "zh-CN": "\u8BF7\u5148\u9009\u62E9\u6536\u4EF6\u4EBA\uFF0C\u518D\u6DFB\u52A0\u6BD4\u8F83\u89C4\u5219\u3002"
  },
  "Search recipient values": {
    de: "Empf\xE4ngerwerte suchen",
    es: "Buscar valores de destinatarios",
    fr: "Rechercher des valeurs de destinataire",
    "zh-CN": "\u641C\u7D22\u6536\u4EF6\u4EBA\u6570\u636E"
  },
  "Find next": {
    de: "Weitersuchen",
    es: "Buscar siguiente",
    fr: "Rechercher le suivant",
    "zh-CN": "\u67E5\u627E\u4E0B\u4E00\u9879"
  },
  "No matching recipient.": {
    de: "Kein passender Empf\xE4nger.",
    es: "No hay destinatarios coincidentes.",
    fr: "Aucun destinataire correspondant.",
    "zh-CN": "\u6CA1\u6709\u5339\u914D\u7684\u6536\u4EF6\u4EBA\u3002"
  },
  "No merge errors found.": {
    de: "Keine Seriendruckfehler gefunden.",
    es: "No se encontraron errores de combinaci\xF3n.",
    fr: "Aucune erreur de fusion d\xE9tect\xE9e.",
    "zh-CN": "\u672A\u53D1\u73B0\u90AE\u4EF6\u5408\u5E76\u9519\u8BEF\u3002"
  },
  "No recipients are included.": {
    de: "Keine Empf\xE4nger eingeschlossen.",
    es: "No se ha incluido ning\xFAn destinatario.",
    fr: "Aucun destinataire inclus.",
    "zh-CN": "\u672A\u5305\u542B\u4EFB\u4F55\u6536\u4EF6\u4EBA\u3002"
  },
  "Unknown field": {
    de: "Unbekanntes Feld",
    es: "Campo desconocido",
    fr: "Champ inconnu",
    "zh-CN": "\u672A\u77E5\u57DF"
  },
  "Invalid field instruction": {
    de: "Ung\xFCltige Feldanweisung",
    es: "Instrucci\xF3n de campo no v\xE1lida",
    fr: "Instruction de champ non valide",
    "zh-CN": "\u65E0\u6548\u7684\u57DF\u6307\u4EE4"
  },
  "Unsupported merge field": {
    de: "Nicht unterst\xFCtztes Seriendruckfeld",
    es: "Campo de combinaci\xF3n no compatible",
    fr: "Champ de fusion non pris en charge",
    "zh-CN": "\u4E0D\u652F\u6301\u7684\u5408\u5E76\u57DF"
  },
  "Record rule in an unsupported location": {
    de: "Datensatzregel an einer nicht unterst\xFCtzten Stelle",
    es: "Regla de registro en una ubicaci\xF3n no admitida",
    fr: "R\xE8gle d\u2019enregistrement \xE0 un emplacement non pris en charge",
    "zh-CN": "\u8BB0\u5F55\u89C4\u5219\u4F4D\u4E8E\u4E0D\u652F\u6301\u7684\u4F4D\u7F6E"
  },
  "Additional issues were found.": {
    de: "Weitere Probleme wurden gefunden.",
    es: "Se encontraron m\xE1s problemas.",
    fr: "D\u2019autres probl\xE8mes ont \xE9t\xE9 d\xE9tect\xE9s.",
    "zh-CN": "\u8FD8\u53D1\u73B0\u4E86\u5176\u4ED6\u95EE\u9898\u3002"
  },
  "Edit Individual Documents": {
    de: "Einzelne Dokumente bearbeiten",
    es: "Editar documentos individuales",
    fr: "Modifier des documents individuels",
    "zh-CN": "\u7F16\u8F91\u5355\u4E2A\u6587\u6863"
  },
  "Print Documents": {
    de: "Dokumente drucken",
    es: "Imprimir documentos",
    fr: "Imprimer les documents",
    "zh-CN": "\u6253\u5370\u6587\u6863"
  },
  "Send Email Messages": {
    de: "E-Mail-Nachrichten senden",
    es: "Enviar mensajes de correo electr\xF3nico",
    fr: "Envoyer des messages \xE9lectroniques",
    "zh-CN": "\u53D1\u9001\u7535\u5B50\u90AE\u4EF6"
  },
  "This editor has no mail delivery service.": {
    de: "Dieser Editor hat keinen E-Mail-Versanddienst.",
    es: "Este editor no tiene servicio de env\xEDo de correo.",
    fr: "Cet \xE9diteur ne dispose pas de service d\u2019envoi de courriels.",
    "zh-CN": "\u6B64\u7F16\u8F91\u5668\u6CA1\u6709\u90AE\u4EF6\u53D1\u9001\u670D\u52A1\u3002"
  },
  "No output was produced because the rules skipped every recipient.": {
    de: "Kein Ergebnis, da die Regeln alle Empf\xE4nger \xFCbersprungen haben.",
    es: "No se gener\xF3 ning\xFAn documento porque las reglas omitieron todos los destinatarios.",
    fr: "Aucun document produit, car les r\xE8gles ont ignor\xE9 tous les destinataires.",
    "zh-CN": "\u89C4\u5219\u8DF3\u8FC7\u4E86\u6240\u6709\u6536\u4EF6\u4EBA\uFF0C\u56E0\u6B64\u6CA1\u6709\u751F\u6210\u6587\u6863\u3002"
  },
  "This merge exceeds the editor size limit. Select fewer recipients or use a smaller template.": {
    de: "Dieser Seriendruck \xFCberschreitet die Gr\xF6\xDFenbeschr\xE4nkung. W\xE4hlen Sie weniger Empf\xE4nger oder eine kleinere Vorlage.",
    es: "La combinaci\xF3n supera el l\xEDmite. Selecciona menos destinatarios o usa una plantilla m\xE1s peque\xF1a.",
    fr: "Cette fusion d\xE9passe la limite. S\xE9lectionnez moins de destinataires ou utilisez un mod\xE8le plus petit.",
    "zh-CN": "\u6B64\u5408\u5E76\u8D85\u51FA\u7F16\u8F91\u5668\u5927\u5C0F\u9650\u5236\u3002\u8BF7\u9009\u62E9\u66F4\u5C11\u7684\u6536\u4EF6\u4EBA\u6216\u4F7F\u7528\u8F83\u5C0F\u7684\u6A21\u677F\u3002"
  },
  "The merge could not be completed.": {
    de: "Der Seriendruck konnte nicht abgeschlossen werden.",
    es: "No se pudo completar la combinaci\xF3n.",
    fr: "Impossible de terminer la fusion.",
    "zh-CN": "\u65E0\u6CD5\u5B8C\u6210\u90AE\u4EF6\u5408\u5E76\u3002"
  },
  "This recipient is skipped by a merge rule.": {
    de: "Dieser Empf\xE4nger wird durch eine Regel \xFCbersprungen.",
    es: "Una regla omite este destinatario.",
    fr: "Une r\xE8gle ignore ce destinataire.",
    "zh-CN": "\u5408\u5E76\u89C4\u5219\u8DF3\u8FC7\u4E86\u6B64\u6536\u4EF6\u4EBA\u3002"
  }
};
function mailingsText(locale, label) {
  return locale === "en" ? label : translations[label][locale];
}

// raw-css:src/docx/mailings/dialog.css?raw
var dialog_default = `.dve-mailings-dialog {
	--office-dialog-width: min(640px, 90vw);
	--office-dialog-max-width: min(640px, 90vw);
}
.dve-mailings-content {
	display: grid;
	gap: 8px;
}
.dve-mailings-content p {
	margin: 0;
}
.dve-mailings-example {
	white-space: pre-wrap;
}
.dve-mailings-content button {
	min-height: 30px;
	padding: 0 14px;
	border: 1px solid var(--office-border);
	border-radius: var(--office-radius);
	background: var(--surface);
	color: var(--ink);
	font: inherit;
}
.dve-mailings-content button:disabled {
	opacity: 0.55;
}
.dve-mailings-content input[type='checkbox'] {
	height: auto;
}
.dve-mailings-table {
	max-height: 36vh;
	overflow: auto;
}
.dve-mailings-table table {
	border-collapse: collapse;
	text-align: start;
}
.dve-mailings-table :is(th, td) {
	padding: 4px 8px;
	max-width: 180px;
	overflow: hidden;
	text-overflow: ellipsis;
	white-space: nowrap;
	border-bottom: 1px solid var(--office-border);
	text-align: start;
}
.dve-mailings-pager {
	display: flex;
	gap: 8px;
	align-items: center;
}
.dve-mailings-content [hidden] {
	display: none;
}
.dve-label-details {
	display: grid;
	grid-template-columns: minmax(0, 340px) minmax(0, 1fr);
	gap: 12px;
	align-items: start;
}
.dve-label-values {
	display: grid;
	gap: 6px;
}
.dve-label-preview svg {
	display: block;
	max-width: 100%;
	height: auto;
	color: var(--ink);
}
.dve-label-issue {
	color: var(--office-danger, #a4262c);
}
@media (max-width: 560px) {
	.dve-label-details {
		grid-template-columns: minmax(0, 1fr);
	}
}
`;

// src/docx/mailings/dialog.ts
function createMailingsDialog(host, title, locale, heading) {
  let element = createDialogShell(heading ?? translate(locale, title), "dve-mailings-dialog");
  element.setAttribute("close-label", translate(locale, "Close"));
  let style = document.createElement("style");
  style.textContent = dialog_default;
  let content = document.createElement("div");
  content.className = "dve-mailings-content", element.append(style, content);
  let closeCallbacks = /* @__PURE__ */ new Set(), close = () => {
    setDialogOpen(element, false), element.remove();
    for (let callback of closeCallbacks) callback();
    closeCallbacks.clear();
  };
  return onDialogDismiss(element, close), {
    element,
    content,
    t: (label) => mailingsText(locale, label),
    close,
    onClose(callback) {
      closeCallbacks.add(callback);
    },
    actions(...buttons) {
      let dismiss = dialogButton(translate(locale, buttons.length ? "Cancel" : "Close"));
      dismiss.addEventListener("click", close), element.append(dialogActions(dismiss, ...buttons));
    },
    show() {
      host.querySelector(".dve-frame")?.append(element), setDialogOpen(element, true);
    }
  };
}
function dialogMessage(dialog, text) {
  let message = document.createElement("p");
  return message.textContent = dialog.t(text), dialog.content.append(message), message;
}
function dialogChoice(dialog, label, run, reason) {
  let button = dialogButton(dialog.t(label));
  return reason && (button.disabled = true, button.title = dialog.t(reason), dialogMessage(dialog, reason)), button.addEventListener("click", run), button;
}
function dialogSubmit(dialog, locale, run) {
  let ok = dialogButton(translate(locale, "OK"), true);
  return ok.addEventListener("click", run), dialog.actions(ok), ok;
}
var fieldLabels = {
  FirstName: "First name",
  LastName: "Last name",
  Company: "Company",
  Address1: "Address line 1",
  Address2: "Address line 2",
  City: "City",
  State: "State or province",
  PostalCode: "Postal code",
  CountryorRegion: "Country or region",
  CourtesyTitle: "Courtesy title",
  MiddleName: "Middle name",
  Suffix: "Name suffix",
  Nickname: "Nickname",
  SpouseCourtesyTitle: "Partner courtesy title",
  SpouseFirstName: "Partner first name",
  SpouseMiddleName: "Partner middle name",
  SpouseLastName: "Partner last name",
  SpouseNickname: "Partner nickname",
  SpouseSuffix: "Partner name suffix",
  EmailAddress: "Email address column"
};
function fieldDialog(dialog, locale, fields, insert) {
  let select = selectOf(fields.map((field) => [field, field]));
  dialog.content.append(labelled(dialog.t("Merge field"), select)), dialogSubmit(dialog, locale, () => {
    dialog.close(), insert([mailMergeField(select.value)]);
  });
}
function matchFieldsDialog(dialog, locale, fields, current, apply) {
  let controls = mailMergeAddressFields.map((name) => {
    let select = selectOf([
      ["", dialog.t("Unmatched")],
      ...fields.map((field) => [field, field])
    ]);
    return select.value = matchMailMergeField(name, fields, current), dialog.content.append(labelled(dialog.t(fieldLabels[name]), select)), { name, select };
  });
  dialogSubmit(dialog, locale, () => {
    let mappings = current.map((mapping) => ({ ...mapping }));
    for (let { name, select } of controls)
      setMailMergeFieldMapping(mappings, name, fields, select.value);
    dialog.close(), apply(mappings);
  });
}
function nativeFieldDialog(dialog, locale, kind, fields, mappings, insert) {
  let { t } = dialog, name = selectOf([
    ["full", t("First and last name")],
    ["first", t("First name")],
    ["last", t("Title and last name")],
    ...kind === "address" ? [["none", t("Omit name")]] : []
  ]);
  matchMailMergeField("LastName", fields, mappings) ? kind === "greeting" && (name.value = "last") : name.value = "first", dialog.content.append(labelled(t("Recipient name"), name));
  let nameValue = () => name.value === "first" || name.value === "last" ? name.value : "full", runs;
  if (kind === "greeting") {
    let greeting = textInput(), punctuation = textInput(), fallback = textInput();
    greeting.maxLength = fallback.maxLength = 128, punctuation.maxLength = 8, greeting.value = t("Dear"), punctuation.value = ",", fallback.value = t("Dear Sir or Madam,"), dialog.content.append(
      labelled(t("Greeting"), greeting),
      labelled(t("Punctuation"), punctuation),
      labelled(t("Greeting for missing names"), fallback)
    ), runs = () => mailMergeGreetingLine({
      name: nameValue(),
      before: greeting.value,
      after: punctuation.value,
      fallback: fallback.value,
      language: locale
    });
  } else {
    let company = checkbox(t("Include company")), street = checkbox(t("Include postal address")), order = checkbox(t("Format address for recipient country"));
    company.input.checked = street.input.checked = order.input.checked = true;
    let country = selectOf([
      ["1", t("Always include country")],
      ["0", t("Omit country")],
      ["2", t("Exclude named country")]
    ]), exclude = textInput();
    exclude.maxLength = 128;
    let exclusion = labelled(t("Country or region"), exclude);
    exclusion.hidden = true, country.addEventListener("change", () => exclusion.hidden = country.value !== "2"), dialog.content.append(
      company.wrapper,
      street.wrapper,
      order.wrapper,
      labelled(t("Country or region"), country),
      exclusion
    ), runs = () => mailMergeAddressBlock({
      name: name.value === "none" ? name.value : nameValue(),
      company: company.input.checked,
      street: street.input.checked,
      formatByCountry: order.input.checked,
      language: locale,
      country: country.value === "0" || country.value === "2" ? country.value : "1",
      ...country.value === "2" && { excludeCountry: exclude.value }
    });
  }
  dialogSubmit(dialog, locale, () => {
    dialog.close(), insert(runs());
  });
}
function rulesDialog(dialog, locale, fields, insert) {
  let { t } = dialog, rules = [
    ["IF", "IF\u2026THEN\u2026ELSE"],
    ["NEXT", "NEXT"],
    ["NEXTIF", "NEXT IF"],
    ["SKIPIF", "SKIP IF"],
    ["MERGEREC", "MERGEREC"],
    ["MERGESEQ", "MERGESEQ"],
    ["ASK", "ASK"],
    ["FILLIN", "FILL-IN"],
    ["REF", t("Insert default answer (REF)")]
  ], kind = selectOf(rules), field = selectOf(fields.map((name) => [name, name])), comparison = selectOf(mailMergeComparisons.map((op) => [op, op])), value = textInput(), yes = textInput(), no = textInput(), bookmark = textInput(), prompt = textInput(), answer = textInput(), once = checkbox(t("Ask once for this merge"));
  for (let input of [value, yes, no, prompt, answer]) input.maxLength = 1024;
  bookmark.maxLength = 40;
  let condition = row(
    labelled(t("Merge field"), field),
    labelled(t("Comparison"), comparison),
    labelled(t("Compare with"), value)
  ), branches = row(labelled(t("Then insert"), yes), labelled(t("Otherwise insert"), no)), bookmarkRow = labelled(t("Bookmark"), bookmark), prompts = row(labelled(t("Prompt"), prompt), labelled(t("Default answer"), answer));
  dialog.content.append(
    labelled(t("Rule"), kind),
    condition,
    branches,
    bookmarkRow,
    prompts,
    once.wrapper
  );
  let missing = dialogMessage(dialog, "Select recipients before adding a comparison rule."), ok = dialogSubmit(dialog, locale, () => {
    let op = mailMergeComparisons.find((item) => item === comparison.value), runs;
    switch (kind.value) {
      case "IF":
      case "NEXTIF":
      case "SKIPIF":
        if (!op || !field.value) return;
        runs = mailMergeRule({
          kind: kind.value,
          field: field.value,
          operator: op,
          value: value.value,
          yes: yes.value,
          no: no.value
        });
        break;
      case "ASK":
      case "FILLIN":
        runs = mailMergeRule({
          kind: kind.value,
          bookmark: bookmark.value,
          prompt: prompt.value,
          answer: answer.value,
          once: once.input.checked
        });
        break;
      case "REF":
        runs = mailMergeRule({ kind: "REF", bookmark: bookmark.value });
        break;
      case "NEXT":
      case "MERGEREC":
      case "MERGESEQ":
        runs = mailMergeRule({ kind: kind.value });
        break;
      default:
        return;
    }
    dialog.close(), insert(runs);
  }), update = () => {
    let conditional = ["IF", "NEXTIF", "SKIPIF"].includes(kind.value), named = kind.value === "ASK" || kind.value === "REF", usesPrompt = kind.value === "ASK" || kind.value === "FILLIN";
    condition.hidden = !conditional || !field.value, branches.hidden = kind.value !== "IF" || !field.value, bookmarkRow.hidden = !named, prompts.hidden = !usesPrompt, missing.hidden = !conditional || !!field.value, once.wrapper.hidden = !usesPrompt, ok.disabled = !missing.hidden || named && !/^[A-Za-z][A-Za-z0-9_]{0,39}$/.test(bookmark.value);
  };
  kind.addEventListener("change", update), bookmark.addEventListener("input", update), update();
}

// src/docx/mailings/projection.ts
var MailingsProjection = class {
  constructor(core) {
    this.core = core;
  }
  core;
  layout;
  preview;
  scroll;
  status;
  show(model, record, count, skipped) {
    if (this.preview = model, this.mount()?.relayoutNow(model), this.status) {
      let { locale } = this.core, label = `${mailingsText(locale, "Record")} ${record} / ${count}`;
      this.status.value = skipped ? `${label} \xB7 ${mailingsText(locale, "This recipient is skipped by a merge rule.")}` : label;
    }
  }
  stop() {
    this.preview = void 0, this.unmount();
  }
  print(model) {
    let layout = this.mount();
    try {
      layout?.print(model, (text) => emit(this.core.element, "document-warning", text));
    } finally {
      this.preview ? layout?.relayoutNow(this.preview) : this.unmount();
    }
  }
  mount() {
    if (this.layout) return this.layout;
    let { core } = this, { canvas, paper } = core.shell;
    if (canvas)
      return this.scroll = { top: canvas.scrollTop, left: canvas.scrollLeft }, this.layout = createPrintLayoutController(
        canvas,
        () => {
        },
        (part, contentType) => core.imageMedia.urlFor(part, contentType),
        void 0,
        () => core.reviewDisplayMode,
        void 0,
        () => ({ pageReferenceLanguage: core.locale })
      ), this.layout.element.dataset.mergeProjection = "", this.layout.setActive(true), this.status = document.createElement("output"), this.status.className = "dve-mailings-record", canvas.append(this.status, this.layout.element), canvas.dataset.mailMergePreview = "", paper && (paper.inert = true), canvas.scrollTop = 0, this.layout;
  }
  unmount() {
    this.layout?.element.remove(), this.status?.remove(), this.status = void 0, this.layout = void 0;
    let { canvas, paper } = this.core.shell;
    canvas?.hasAttribute("data-mail-merge-preview") && (delete canvas.dataset.mailMergePreview, paper && (paper.inert = false), this.scroll && (canvas.scrollTop = this.scroll.top, canvas.scrollLeft = this.scroll.left), this.scroll = void 0);
  }
};

// src/docx/mailings/recipient-dialog.ts
var PAGE_SIZE = 20;
function editRecipientList(dialog, locale, data, initial, apply) {
  let { t } = dialog, fields = (data.fields ?? []).map((field) => [field, field]), filter = textInput();
  filter.maxLength = 128, filter.value = initial.filter;
  let filterBy = selectOf([["", t("All columns")], ...fields]);
  filterBy.value = initial.filterField;
  let sort = selectOf([["", t("Source order")], ...fields]);
  sort.value = initial.sortField;
  let descending = checkbox(t("Descending"));
  descending.input.checked = initial.descending;
  let wrapper = document.createElement("div");
  wrapper.className = "dve-mailings-table";
  let table = document.createElement("table");
  table.setAttribute("aria-label", dialog.element.dataset.title ?? ""), wrapper.append(table);
  let header = table.createTHead().insertRow();
  for (let label of [t("Include"), t("Record"), ...fields.map(([name]) => name)]) {
    let th = document.createElement("th");
    th.scope = "col", th.textContent = label, header.append(th);
  }
  let body = table.createTBody(), count = document.createElement("output");
  count.setAttribute("aria-live", "polite");
  let previous = dialogButton(t("Previous")), next = dialogButton(t("Next")), pager = document.createElement("div");
  pager.className = "dve-mailings-pager", pager.append(previous, count, next), dialog.content.append(
    row(labelled(t("Filter recipients"), filter), labelled(t("Filter column"), filterBy)),
    row(labelled(t("Sort by"), sort), descending.wrapper),
    wrapper,
    pager
  );
  let excluded = new Set(initial.excluded), settings = () => ({
    excluded,
    filter: filter.value,
    filterField: filterBy.value,
    sortField: sort.value,
    descending: descending.input.checked
  }), sourceIndex = new Map(data.records.map((record, index) => [record, index + 1])), visible = [], page = 0, render = () => {
    let start = page * PAGE_SIZE, end = Math.min(start + PAGE_SIZE, visible.length);
    body.replaceChildren();
    for (let record of visible.slice(start, end)) {
      let tr = body.insertRow(), number = String(sourceIndex.get(record)), include = document.createElement("input");
      include.type = "checkbox", include.checked = !excluded.has(record), include.setAttribute("aria-label", `${t("Include")}: ${t("Record")} ${number}`), include.addEventListener("change", () => {
        include.checked ? excluded.delete(record) : excluded.add(record);
      }), tr.insertCell().append(include), tr.insertCell().textContent = number;
      for (let [field] of fields) {
        let cell = tr.insertCell();
        cell.textContent = recipientText(record, field).slice(0, 256);
      }
    }
    count.value = `${visible.length ? start + 1 : 0}\u2013${end} / ${visible.length}`, previous.disabled = page === 0, next.disabled = end === visible.length;
  }, update = () => {
    visible = selectedRecipients(data, settings(), locale, true).records, page = 0, render();
  }, timer;
  filter.addEventListener("input", () => {
    clearTimeout(timer), timer = setTimeout(() => {
      dialog.element.isConnected && update();
    }, 120);
  });
  for (let control of [filterBy, sort, descending.input])
    control.addEventListener("change", update);
  previous.addEventListener("click", () => {
    page--, render();
  }), next.addEventListener("click", () => {
    page++, render();
  }), dialogSubmit(dialog, locale, () => {
    clearTimeout(timer), dialog.close(), apply(settings());
  }), update();
}

// src/docx/mailings/workflow-dialogs.ts
function startDialog(dialog, locale, current, blank, apply) {
  let select = selectOf([
    ["formLetters", dialog.t("Letters")],
    ["catalog", dialog.t("Directory")],
    ["envelopes", dialog.t("Envelopes")],
    ["mailingLabels", dialog.t("Labels")],
    ["", dialog.t("Normal Word Document")]
  ]);
  if (!blank) {
    for (let option of select.options)
      (option.value === "envelopes" || option.value === "mailingLabels") && (option.disabled = option.value !== current);
    dialogMessage(dialog, "Start with an empty document to set up envelopes or labels.");
  }
  select.value = current ?? "", select.selectedIndex < 0 && (select.value = ""), dialog.content.append(labelled(dialog.element.dataset.title ?? "", select)), dialogSubmit(dialog, locale, () => {
    let type = select.value;
    dialog.close(), apply(
      type === "catalog" || type === "formLetters" || type === "envelopes" || type === "mailingLabels" ? type : void 0
    );
  });
}
function sourceDialog(dialog, provider, choose) {
  let input = document.createElement("input");
  input.type = "file", input.accept = ".csv,.tsv,.xlsx", input.hidden = true, input.addEventListener("change", () => {
    let file = input.files?.[0];
    file && (dialog.close(), choose(file));
  }), dialog.content.append(
    dialogChoice(dialog, "Choose a CSV, TSV, or XLSX file", () => input.click()),
    input,
    dialogChoice(
      dialog,
      "Use host recipients",
      () => {
        dialog.close(), choose();
      },
      provider ? void 0 : "The host has not registered a recipient provider."
    )
  ), dialog.actions();
}
function findDialog(dialog, locale, data, record, found) {
  let query = textInput();
  query.maxLength = 128, dialog.content.append(labelled(dialog.t("Search recipient values"), query));
  let status = document.createElement("p");
  status.setAttribute("role", "status"), dialog.content.append(status);
  let next = dialogButton(dialog.t("Find next"), true), search = () => {
    let term = query.value.trim().toLocaleLowerCase(locale);
    if (!term) return;
    let size = data.records.length;
    for (let offset = 0; offset < size; offset++) {
      let index = (record + offset) % size, candidate = data.records[index];
      if (candidate && recipientMatches(candidate, data.fields ?? [], term, locale)) {
        dialog.close(), found(index + 1);
        return;
      }
    }
    status.textContent = dialog.t("No matching recipient.");
  };
  next.disabled = true, query.addEventListener("input", () => {
    status.textContent = "", next.disabled = !query.value.trim();
  }), query.addEventListener("keydown", (event) => {
    event.key === "Enter" && (event.preventDefault(), search());
  }), next.addEventListener("click", search), dialog.actions(next);
}
var issueLabels = {
  "no-recipients": "No recipients are included.",
  "unknown-field": "Unknown field",
  "invalid-instruction": "Invalid field instruction",
  "unsupported-field": "Unsupported merge field",
  "record-advance-disabled": "An email merge cannot advance to another recipient.",
  "invalid-record-rule-location": "Record rule in an unsupported location"
};
function checkDialog(dialog, issues) {
  if (!issues.length) dialogMessage(dialog, "No merge errors found.");
  else {
    let list = document.createElement("ul");
    for (let issue of issues.slice(0, 100)) {
      let item = document.createElement("li"), label = dialog.t(issueLabels[issue.code]);
      item.textContent = issue.code === "no-recipients" ? label : `${dialog.t("Record")} ${issue.recordNumber} \xB7 ${label} \xB7 ${issue.field.slice(0, 128)}`, list.append(item);
    }
    dialog.content.append(list), issues.length > 100 && dialogMessage(dialog, "Additional issues were found.");
  }
  dialog.actions();
}
function finishDialog(dialog, finish, emailReason) {
  let choose = (destination) => () => {
    dialog.close(), finish(destination);
  };
  dialog.content.append(
    dialogChoice(dialog, "Edit Individual Documents", choose("document")),
    dialogChoice(dialog, "Print Documents", choose("print")),
    dialogChoice(dialog, "Send Email Messages", choose("email"), emailReason)
  ), dialog.actions();
}

// src/docx/mailings/recipient-file.ts
function readLocalRecipients(file) {
  let delimiter = readRecipientDelimiter();
  if (typeof Worker > "u") return readRecipientFile(file, delimiter);
  let worker;
  try {
    worker = new Worker(new URL("./mailings-recipient-worker.js", import.meta.url), {
      type: "module"
    });
  } catch {
    return readRecipientFile(file, delimiter);
  }
  return new Promise((resolve, reject) => {
    let finish = () => {
      clearTimeout(timeout), worker.terminate();
    }, timeout = setTimeout(() => {
      finish(), reject(new Error("Reading recipients timed out."));
    }, 6e4);
    worker.addEventListener(
      "error",
      (event) => {
        event.preventDefault(), finish(), readRecipientFile(file, delimiter).then(resolve, reject);
      },
      { once: true }
    ), worker.addEventListener(
      "message",
      (event) => {
        finish(), event.data ? resolve(event.data) : reject(new Error("Could not read recipients."));
      },
      { once: true }
    ), worker.postMessage({ file, delimiter });
  });
}
var MAX_DRAFTS = 5, MAX_DRAFT_URL = 1800, DOCX_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
function address(value) {
  if (typeof value != "string" || value.length > 254) return;
  let trimmed = value.trim();
  return /^[A-Z0-9.!$'*+/=^_`{|}~-]+@[A-Z0-9](?:[A-Z0-9-]*[A-Z0-9])?(?:\.[A-Z0-9](?:[A-Z0-9-]*[A-Z0-9])?)+$/i.test(
    trimmed
  ) ? trimmed : void 0;
}
function emailColumns(data) {
  return (data.fields ?? []).filter(
    (field) => data.records.some((record) => Object.hasOwn(record, field) && address(record[field]))
  );
}
function draftTemplate(model) {
  return model.blocks.every(
    (block) => block.type === "paragraph" && block.runs.every((run) => !run.image && !run.noteReference && !run.equation && !run.symbol)
  ) && !(model.footnotes?.length || model.endnotes?.length || model.sections?.some((section) => section.headers || section.footers));
}
function emailUnavailable(core, data) {
  if (core.emailProvider === false) return "Email merge is disabled by the host.";
  if (!emailColumns(data).length) return "Select recipients with an email address column.";
  if (!core.emailProvider && (data.records.length > MAX_DRAFTS || !draftTemplate(core.model)))
    return "A host email provider is required for more than five recipients or non-text documents.";
}
function emailDialog(dialog, core, data, apply) {
  let { t } = dialog, fields = emailColumns(data), column = selectOf(fields.map((name) => [name, name])), matched = matchMailMergeField("EmailAddress", fields, core.model.mailMerge?.fieldMappings);
  matched && (column.value = matched);
  let subject = textInput();
  subject.maxLength = 256;
  let provider = core.emailProvider, format = selectOf([
    ["text", t("Plain text")],
    ...provider ? [
      ["html", "HTML"],
      ["docx", t("DOCX attachment")]
    ] : []
  ]);
  dialog.content.append(
    labelled(t("Email address column"), column),
    labelled(t("Subject"), subject),
    labelled(t("Email format"), format)
  ), provider || dialogMessage(dialog, "Prepare one draft per recipient in your email app.");
  let proceed = dialogButton(t(provider ? "Review email merge" : "Prepare email drafts"), true);
  proceed.addEventListener("click", () => {
    let choice = format.value;
    choice !== "text" && (!provider || choice !== "html" && choice !== "docx") || fields.includes(column.value) && (apply({ column: column.value, subject: subject.value.replace(/[\r\n]/g, " "), format: choice }), dialog.close());
  }), dialog.actions(proceed);
}
var htmlEscape = (text) => text.replace(/[&<>"']/g, (value) => {
  switch (value) {
    case "&":
      return "&amp;";
    case "<":
      return "&lt;";
    case ">":
      return "&gt;";
    case '"':
      return "&quot;";
    default:
      return "&#39;";
  }
});
function emailHtml(blocks) {
  return blocks.map((block) => block.type === "table" ? `<table>${block.rows.map(
    (row2) => `<tr>${row2.map((cell) => `<td>${emailHtml(cell.paragraphs)}</td>`).join("")}</tr>`
  ).join("")}</table>` : `<p>${block.runs.map((run) => {
    if (run.fieldCode || run.fieldChar) return "";
    let text = htmlEscape(run.text).replace(/\r\n?|\n/g, "<br>");
    return run.bold && (text = `<strong>${text}</strong>`), run.italic && (text = `<em>${text}</em>`), text;
  }).join("")}</p>`).join("");
}
function prepareEmailMerge(model, data, selection, options) {
  let result = finishMailMergeIndividually(model, data, options), jobs = result.documents.map(({ recordNumber, document: document2 }) => {
    let record = data.records[recordNumber - 1];
    return { to: record && Object.hasOwn(record, selection.column) ? address(record[selection.column]) : void 0, document: document2, recordNumber };
  });
  return { ...result, jobs };
}
function draftUrl(job, subject) {
  if (!job.to) return;
  let encode = (value) => encodeURIComponent(value.replace(/[\uD800-\uDFFF]/gu, "\uFFFD")), [local, domain] = job.to.split("@"), text = plainText(job.document).replace(/\r\n?|\n/g, `\r
`);
  if (text.length > MAX_DRAFT_URL) return;
  let url = `mailto:${encode(local ?? "")}@${domain}?subject=${encode(subject)}&body=${encode(text)}`;
  return url.length <= MAX_DRAFT_URL ? url : void 0;
}
function reviewMailDrafts(dialog, jobs, subject) {
  let drafts = jobs.map((job) => ({ to: job.to, href: draftUrl(job, subject) }));
  if (drafts.length > MAX_DRAFTS || drafts.some(({ href }) => !href))
    dialogMessage(dialog, "A message is too large for an email draft. Use a host email provider.");
  else {
    dialogMessage(dialog, "Open each draft and send it from your email app.");
    let list = document.createElement("ul");
    for (let { to, href } of drafts) {
      if (!href || !to) continue;
      let item = document.createElement("li"), link = document.createElement("a");
      link.href = href, link.textContent = to, item.append(link), list.append(item);
    }
    dialog.content.append(list);
  }
  dialog.actions();
}
function reviewProviderEmail(dialog, jobs, selection, confirm) {
  if (selection.format === "docx" && jobs.length > 10) {
    dialogMessage(dialog, "Select at most ten recipients for DOCX attachments."), dialog.actions();
    return;
  }
  dialogMessage(dialog, "Send the merged messages through the host email provider?");
  let details = document.createElement("p");
  details.textContent = `${dialog.t("Subject")}: ${selection.subject}`;
  let list = document.createElement("ul");
  list.className = "dve-mailings-table";
  for (let job of jobs) {
    let item = document.createElement("li");
    item.textContent = job.to ?? "", list.append(item);
  }
  dialog.content.append(details, list);
  let send = dialogButton(dialog.t("Send messages"), true);
  send.addEventListener("click", () => {
    confirm(), dialog.close();
  }), dialog.actions(send);
}
async function deliverEmail(core, provider, jobs, selection, current) {
  let messages = [], size = 0, sent = 0;
  try {
    for (let job of jobs) {
      if (!current() || !job.to) return { sent };
      let base = { recipients: [job.to], subject: selection.subject };
      if (selection.format === "docx") {
        let bytes = await saveEditorModel(core, job.document, "merged");
        size += bytes.length, messages.push({
          ...base,
          text: "",
          attachments: [
            { fileName: `merged-${job.recordNumber}.docx`, contentType: DOCX_TYPE, bytes }
          ]
        });
      } else if (selection.format === "html") {
        let html = emailHtml(job.document.blocks);
        size += html.length * 2, messages.push({ ...base, html, attachments: [] });
      } else {
        let text = plainText(job.document);
        size += text.length * 2, messages.push({ ...base, text, attachments: [] });
      }
      if (size > 16 * 1024 * 1024) throw new RangeError("The email batch exceeds 16 MiB.");
    }
    for (let message of messages) {
      if (!current() || core.emailProvider !== provider) break;
      await provider.send(message), sent++;
    }
    return { sent };
  } catch (cause) {
    return {
      sent,
      error: cause instanceof Error ? cause : new Error("Email merge failed.", { cause })
    };
  }
}

// src/docx/mailings/prompts.ts
function askMergePrompt(show, locale, request) {
  return new Promise((resolve) => {
    show((dialog) => {
      let position = document.createElement("p");
      position.textContent = `${dialog.t("Record")} ${request.recordNumber}`;
      let input = textInput();
      input.maxLength = 1024, input.value = request.defaultAnswer.slice(0, input.maxLength), dialog.content.append(
        position,
        labelled(request.text.slice(0, 1024) || dialog.t("Prompt"), input)
      );
      let accept = () => {
        resolve(input.value), dialog.close();
      };
      dialog.onClose(() => resolve(void 0)), dialogSubmit(dialog, locale, accept), input.addEventListener("keydown", (event) => {
        event.key !== "Enter" || event.isComposing || (event.preventDefault(), accept());
      });
    });
  });
}

// src/docx/mailings/finish.ts
async function finishWorkflow(core, recipients, destination, show, current, print) {
  let title = "Finish & Merge", message = (text) => show(title, (dialog) => {
    dialogMessage(dialog, text), dialog.actions();
  }), model = core.model, provider = core.emailProvider, locale = core.locale, email = destination === "email" ? await new Promise(
    (resolve) => show(title, (dialog) => {
      dialog.onClose(() => resolve(void 0)), emailDialog(dialog, core, recipients, resolve);
    })
  ) : void 0;
  if (destination === "email" && !email || !current()) return;
  let options = await resolveMailMergePrompts(
    model,
    recipients,
    (request) => askMergePrompt((build) => show(title, build), locale, request),
    { locale, ...email && { allowRecordAdvance: false } },
    current
  );
  if (!options || !current()) return;
  if (email) {
    let { issues, jobs } = prepareEmailMerge(model, recipients, email, options);
    if (issues.length) show("Check for Errors", (dialog) => checkDialog(dialog, issues));
    else if (!jobs.length)
      message("No output was produced because the rules skipped every recipient.");
    else if (jobs.some(({ to }) => !to))
      message("A recipient has a missing or invalid email address.");
    else {
      if (provider !== core.emailProvider || provider === false) return;
      if (!provider) show(title, (dialog) => reviewMailDrafts(dialog, jobs, email.subject));
      else {
        if (!await new Promise(
          (resolve) => show(title, (dialog) => {
            dialog.onClose(() => resolve(false)), reviewProviderEmail(dialog, jobs, email, () => resolve(true));
          })
        ) || !current()) return;
        let { sent, error } = await deliverEmail(core, provider, jobs, email, current);
        if (!current()) return;
        show(title, (dialog) => {
          dialogMessage(dialog, "Messages accepted by the provider").append(` ${sent} / ${jobs.length}`), error && dialogMessage(
            dialog,
            "Email delivery stopped. Check with your provider before retrying."
          ), dialog.actions();
        }), error && core.host.reportError(error);
      }
    }
    return;
  }
  let result = finishMailMerge(model, recipients, options);
  if (result.issues.length)
    show("Check for Errors", (dialog) => checkDialog(dialog, result.issues));
  else if (!result.document)
    message("No output was produced because the rules skipped every recipient.");
  else if (destination === "print") print(result.document);
  else {
    let name = (core.shell.chrome?.fileName ?? "Document").replace(/\.[^./\\]+$/, ""), bytes = await saveEditorModel(core, result.document, "merged");
    current() && openMergedDocument(core.element, bytes, `${name}-merged.docx`);
  }
}
async function withStationery(core, key, use) {
  let { view, loadGeneration } = core;
  try {
    let engine = await loadMailMergeStationery();
    core.view === view && core.loadGeneration === loadGeneration && !mailingsReason(core, key) && use(engine);
  } catch (cause) {
    core.view === view && core.loadGeneration === loadGeneration && core.host.reportError(cause);
  }
}
function emptyBody(core) {
  let [block] = core.model.blocks;
  return core.model.blocks.length === 1 && block?.type === "paragraph" && !block.contentControl && !block.bookmarks?.length && !block.permissions?.length && block.runs.length === 1 && !block.runs[0]?.text && !core.view?.state.doc.firstChild?.content.size && !core.model.sections?.some((section) => section.headers || section.footers);
}
function textarea() {
  let input = document.createElement("textarea");
  return input.rows = 3, input.maxLength = 4096, input;
}
function envelopeDialog(dialog, locale, envelopeSizes, apply) {
  let { t } = dialog, delivery = textarea(), returnAddress = textarea(), omit = checkbox(t("Omit return address")), size = selectOf(envelopeSizes.map(({ id, label }) => [id, label])), offset = () => numberInput(0, 12, 0.01), deliveryLeft = offset(), deliveryTop = offset(), returnLeft = offset(), returnTop = offset(), tray = numberInput(0, 65535, 1), position = (left, top) => ({
    leftTwips: left.valueAsNumber * 1440,
    topTwips: top.valueAsNumber * 1440
  }), showReturn = () => {
    returnAddress.disabled = omit.input.checked, returnOffsets.disabled = omit.input.checked;
  }, returnOffsets = fieldset(
    t("Return address position"),
    row(labelled(t("From left (inches)"), returnLeft), labelled(t("From top (inches)"), returnTop))
  );
  omit.input.addEventListener("change", showReturn), dialog.content.append(
    labelled(t("Delivery address"), delivery),
    labelled(t("Return address"), returnAddress),
    omit.wrapper,
    labelled(t("Envelope size"), size),
    fieldset(
      t("Delivery address position"),
      row(
        labelled(t("From left (inches)"), deliveryLeft),
        labelled(t("From top (inches)"), deliveryTop)
      )
    ),
    returnOffsets,
    labelled(t("First-page printer tray (optional)"), tray)
  );
  let controls = [deliveryLeft, deliveryTop, returnLeft, returnTop, tray], ok = dialogSubmit(dialog, locale, () => {
    let selected = envelopeSizes.find(({ id }) => id === size.value);
    if (!selected || controls.some((input) => !input.checkValidity())) return;
    let { valueAsNumber } = tray;
    dialog.close(), apply({
      size: selected.id,
      delivery: delivery.value,
      returnAddress: returnAddress.value,
      omitReturnAddress: omit.input.checked,
      deliveryPosition: position(deliveryLeft, deliveryTop),
      returnPosition: position(returnLeft, returnTop),
      ...Number.isFinite(valueAsNumber) && { firstPageTray: valueAsNumber }
    });
  });
  for (let input of controls)
    input.addEventListener(
      "input",
      () => ok.disabled = controls.some((item) => !item.checkValidity())
    );
}
function applyDocument(core, model, selectDelivery = false) {
  let view = core.view;
  if (!view?.editable) return;
  let next = modelToDoc(model), { doc } = view.state, transaction = closeHistory(view.state.tr);
  next.content.eq(doc.content) || markGenerated(transaction, next.content).replaceWith(0, doc.content.size, next.content);
  for (let key of [
    "pageWidth",
    "pageHeight",
    "marginTop",
    "marginRight",
    "marginBottom",
    "marginLeft",
    "sections",
    "sectionParts",
    "mailMerge"
  ])
    next.attrs[key] !== doc.attrs[key] && transaction.setDocAttribute(key, next.attrs[key]);
  if (selectDelivery) {
    let position = next.lastChild ? next.content.size - next.lastChild.nodeSize : 0;
    transaction.setSelection(Selection.near(transaction.doc.resolve(position), 1));
  } else model.blocks[0]?.type === "table" && transaction.setSelection(Selection.atStart(transaction.doc));
  view.dispatch(transaction);
}
function startLabels(core, { blocks, page, sections }) {
  applyDocument(core, {
    ...core.model,
    blocks,
    page,
    ...sections && { sections },
    mailMerge: { ...core.model.mailMerge, mainDocumentType: "mailingLabels" }
  });
}
async function openLabels(core, model, current) {
  let bytes = await saveDocx(model, void 0, { packageKind: "document", vbaProject: null });
  current() && openMergedDocument(core.element, bytes, "labels.docx");
}
function labelUpdateIssue(dialog) {
  dialogMessage(dialog, "Choose a simple label grid with a small first label."), dialog.actions();
}

// src/docx/mailings/label-preview.ts
var SVG = "http://www.w3.org/2000/svg";
var clips = 0;
function node(name, attributes, text) {
  let element = document.createElementNS(SVG, name);
  for (let [key, value] of Object.entries(attributes)) element.setAttribute(key, String(value));
  return text !== void 0 && (element.textContent = text), element;
}
var finite = (value) => Number.isFinite(value) && value > 0 ? value : 0;
function labelPreview(d, t, unit) {
  let top = finite(d.topMargin), side = finite(d.sideMargin), width = finite(d.width), height = finite(d.height), across = Math.max(1, Math.min(2, Math.floor(finite(d.across)) || 1)), down = Math.max(1, Math.min(2, Math.floor(finite(d.down)) || 1)), hPitch = Math.max(width, finite(d.horizontalPitch)), vPitch = Math.max(height, finite(d.verticalPitch)), pageWidth = finite(d.pageWidth), pageHeight = finite(d.pageHeight), regionWidth = Math.max(side + (across - 1) * hPitch + width * 1.15, 1), regionHeight = Math.max(top + (down - 1) * vPitch + height * 1.15, 1), drawWidth = 188, scale = Math.min(drawWidth / regionWidth, 170 / regionHeight), drawHeight = Math.max(60, regionHeight * scale), H = 40 + drawHeight + 26, x = (value) => 82 + value * scale, y = (value) => 40 + value * scale, svg = node("svg", {
    viewBox: `0 0 340 ${H}`,
    width: 340,
    height: H,
    role: "img",
    "font-size": 9,
    fill: "currentColor"
  }), twipsPerUnit = unit === "in" ? 1440 : 1440 / 2.54, amount = (value) => `${Math.round(finite(value) / twipsPerUnit * 100) / 100} ${t(unit)}`;
  svg.setAttribute(
    "aria-label",
    [
      t("Label preview"),
      `${t("Top margin")} ${amount(d.topMargin)}`,
      `${t("Side margin")} ${amount(d.sideMargin)}`,
      `${t("Label width")} ${amount(d.width)}`,
      `${t("Label height")} ${amount(d.height)}`,
      `${t("Number across")} ${finite(d.across)}`,
      `${t("Number down")} ${finite(d.down)}`
    ].join(", ")
  );
  let clipId = `dve-label-preview-${++clips}`, clip = node("clipPath", { id: clipId });
  clip.append(node("rect", { x: 82, y: 40, width: drawWidth + 8, height: drawHeight + 8 }));
  let sheet = node("g", { "clip-path": `url(#${clipId})` });
  sheet.append(
    node("rect", {
      x: 82,
      y: 40,
      width: Math.max(0, pageWidth * scale),
      height: Math.max(0, pageHeight * scale),
      fill: "var(--surface, #fff)",
      stroke: "currentColor",
      "stroke-width": 1
    })
  );
  for (let row2 = 0; row2 < down; row2++)
    for (let column = 0; column < across; column++)
      sheet.append(
        node("rect", {
          x: x(side + column * hPitch),
          y: y(top + row2 * vPitch),
          width: width * scale,
          height: height * scale,
          rx: 3,
          fill: "none",
          stroke: "currentColor",
          "stroke-dasharray": row2 || column ? "3 2" : ""
        })
      );
  svg.append(clip, sheet);
  let horizontal = (from, to, at, label) => {
    to - from < 1 || svg.append(
      node("path", {
        d: `M${from} ${at}H${to}M${from} ${at - 3}v6M${to} ${at - 3}v6`,
        stroke: "currentColor",
        fill: "none"
      }),
      node("text", { x: (from + to) / 2, y: at - 3, "text-anchor": "middle" }, t(label))
    );
  }, vertical = (from, to, at, label, textY) => {
    if (to - from < 1) return;
    let start = at < 82;
    svg.append(
      node("path", {
        d: `M${at} ${from}V${to}M${at - 3} ${from}h6M${at - 3} ${to}h6`,
        stroke: "currentColor",
        fill: "none"
      }),
      node(
        "text",
        { x: start ? at - 5 : at + 5, y: textY + 3, "text-anchor": start ? "end" : "start" },
        t(label)
      )
    );
  }, labelLeft = x(side), labelTop = y(top);
  horizontal(82, labelLeft, 32, "Side margin"), finite(d.across) > 1 && horizontal(labelLeft, x(side + hPitch), 16, "Horizontal pitch"), horizontal(labelLeft, labelLeft + width * scale, labelTop + height * scale / 2, "Width");
  let marginMiddle = (40 + labelTop) / 2;
  vertical(40, labelTop, 74, "Top margin", marginMiddle);
  let heightMiddle = Math.max(labelTop + height * scale / 2, marginMiddle + 11);
  if (vertical(labelTop, labelTop + height * scale, 74, "Height", heightMiddle), finite(d.down) > 1) {
    let at = Math.min(276, x(side + (across - 1) * hPitch + width) + 8);
    vertical(labelTop, y(top + vPitch), at, "Vertical pitch", (labelTop + y(top + vPitch)) / 2);
  }
  return svg.append(
    node(
      "text",
      { x: 82, y: H - 8 },
      `${t("Number across")}: ${finite(d.across)}   ${t("Number down")}: ${finite(d.down)}`
    )
  ), svg;
}

// src/docx/mailings/label-details.ts
var ISSUE_TEXT = {
  name: "Type a label name.",
  duplicate: "A custom label with this name already exists.",
  number: "Type a number of zero or more for every measurement.",
  across: "The number across must be a whole number from 1 to 15.",
  down: "The number down must be a whole number from 1 to 50.",
  size: "The label height and width must be greater than zero.",
  page: "The page width and height must be greater than zero and at most 22 inches (55.88 cm).",
  pitch: "The horizontal pitch must be at least the label width, and the vertical pitch at least the label height.",
  fit: "The margins, label size and number across or down values produce a page that is larger than the label page size."
}, PAGE_NAMES = {
  letter: "Letter",
  legal: "Legal",
  a4: "A4",
  a5: "A5"
}, UNITS = {
  in: { twips: 1440, step: 0.01 },
  cm: { twips: 1440 / 2.54, step: 0.01 }
}, MEASURES = [
  ["topMargin", "Top margin"],
  ["sideMargin", "Side margin"],
  ["verticalPitch", "Vertical pitch"],
  ["horizontalPitch", "Horizontal pitch"],
  ["height", "Label height"],
  ["width", "Label width"]
];
function labelDetailsDialog(dialog, engine, locale, options) {
  let { t } = dialog, { twips, step } = UNITS[options.unit], suffix = ` (${t(options.unit)})`, toUnit = (value) => String(Math.round(value / twips * 100) / 100), name = textInput();
  name.maxLength = 64, name.value = options.start.name;
  let inputs = /* @__PURE__ */ new Map(), exact = /* @__PURE__ */ new Map(), measure = (key, max) => {
    let input = numberInput(0, max, step);
    return input.value = toUnit(options.start[key]), exact.set(input, [input.value, options.start[key]]), inputs.set(key, input), input;
  }, pageMax = 31680 / twips, fields = MEASURES.map(([key, label]) => labelled(t(label) + suffix, measure(key, pageMax))), across = numberInput(1, 15, 1);
  across.value = String(options.start.across);
  let down = numberInput(1, 50, 1);
  down.value = String(options.start.down);
  let pageSize = selectOf([
    ...engine.labelPageSizes.map(([id]) => [id, t(PAGE_NAMES[id] ?? "Custom size")]),
    ["custom", t("Custom size")]
  ]), pageWidth = measure("pageWidth", pageMax), pageHeight = measure("pageHeight", pageMax), matchPage = () => {
    let width = Number(pageWidth.value) * twips, height = Number(pageHeight.value) * twips, size = engine.labelPageSizes.find(
      ([, w, h]) => Math.abs(w - width) < 15 && Math.abs(h - height) < 15
    );
    pageSize.value = size?.[0] ?? "custom";
  };
  matchPage(), pageSize.addEventListener("change", () => {
    let size = engine.labelPageSizes.find(([id]) => id === pageSize.value);
    size && (pageWidth.value = toUnit(size[1]), pageHeight.value = toUnit(size[2]), exact.set(pageWidth, [pageWidth.value, size[1]]), exact.set(pageHeight, [pageHeight.value, size[2]]), update());
  });
  let preview = document.createElement("div");
  preview.className = "dve-label-preview";
  let message = document.createElement("p");
  message.className = "dve-label-issue", message.setAttribute("role", "alert");
  let read = () => {
    let value = (key) => {
      let input = inputs.get(key), [shown, original] = exact.get(input);
      return input.value === shown ? original : input.value.trim() === "" ? Number.NaN : Number(input.value) * twips;
    };
    return {
      name: name.value,
      topMargin: value("topMargin"),
      sideMargin: value("sideMargin"),
      verticalPitch: value("verticalPitch"),
      horizontalPitch: value("horizontalPitch"),
      height: value("height"),
      width: value("width"),
      across: across.value.trim() === "" ? Number.NaN : Number(across.value),
      down: down.value.trim() === "" ? Number.NaN : Number(down.value),
      pageWidth: value("pageWidth"),
      pageHeight: value("pageHeight")
    };
  }, issue = (d) => {
    let found = engine.labelDimensionIssue(d);
    return found || (options.taken.has(d.name.trim().toLocaleLowerCase("en")) ? "duplicate" : null);
  }, ok, update = () => {
    let d = read(), problem = options.editable ? issue(d) : null;
    message.textContent = problem ? t(ISSUE_TEXT[problem]) : "", message.hidden = !problem, ok && (ok.disabled = !!problem), (!problem || problem === "name" || problem === "duplicate" || problem === "fit") && preview.replaceChildren(labelPreview(d, t, options.unit));
  }, controls = [name, ...inputs.values(), across, down, pageSize];
  for (let control of controls)
    control.disabled = !options.editable, control.addEventListener("input", () => {
      (control === pageWidth || control === pageHeight) && matchPage(), update();
    });
  let form = document.createElement("div");
  form.className = "dve-label-details";
  let values = document.createElement("div");
  if (values.className = "dve-label-values", values.append(
    labelled(t("Label name"), name),
    row(fields[0], fields[1]),
    row(fields[2], fields[3]),
    row(fields[4], fields[5]),
    row(labelled(t("Number across"), across), labelled(t("Number down"), down)),
    labelled(t("Page size"), pageSize),
    row(
      labelled(t("Page width") + suffix, pageWidth),
      labelled(t("Page height") + suffix, pageHeight)
    )
  ), form.append(preview, values), dialog.content.append(form, message), !options.editable) {
    let note = document.createElement("p");
    note.textContent = t(
      "Catalogue labels cannot be changed. Choose New Label to start a custom label from this one."
    ), dialog.content.append(note), dialog.actions();
  }
  options.editable && (ok = dialogSubmit(dialog, locale, () => {
    let d = read();
    if (issue(d)) return update();
    dialog.close(), options.save(engine.customLabelSpec(d));
  })), update();
}

// src/docx/mailings/label-store.ts
var CUSTOM_LABELS_KEY = "ooxml.docx.customLabels", preference = localPreference(CUSTOM_LABELS_KEY, (value) => value);
function readCustomLabels(parse) {
  return parse(preference.get());
}
function writeCustomLabels(labels) {
  preference.set(
    labels.map(
      ({
        product,
        columns,
        rows,
        pageWidth,
        pageHeight,
        left,
        top,
        width,
        height,
        gap,
        verticalGap
      }) => ({
        product,
        columns,
        rows,
        pageWidth,
        pageHeight,
        left,
        top,
        width,
        height,
        gap,
        verticalGap
      })
    )
  );
}

// src/docx/mailings/labels-dialog.ts
function labelSize(spec) {
  let inches = spec.pageWidth === 12240, value = (twips) => inches ? `${Math.round(twips / 1440 * 100) / 100} in` : `${Math.round(twips / 1440 * 254) / 10} mm`;
  return `${value(spec.width)} \xD7 ${value(spec.height)}`;
}
function textarea2() {
  let input = document.createElement("textarea");
  return input.rows = 3, input.maxLength = 4096, input;
}
var lower = (name) => name.trim().toLocaleLowerCase("en");
function labelsDialog(dialog, engine, merge, apply, context) {
  let { t } = dialog, custom = engine.CUSTOM_LABEL_VENDOR, vendor = selectOf([
    ...engine.labelVendors.map((value) => [value, value]),
    [custom, t("Custom labels")]
  ]), search = textInput();
  search.maxLength = 32, search.type = "search";
  let product = selectOf([]);
  product.size = 6;
  let text = textarea2(), mode = selectOf([
    ["page", t("Full page of the same label")],
    ["single", t("Single label")]
  ]), sheetRow = numberInput(1, 10, 1), column = numberInput(1, 3, 1), location = row(labelled(t("Label row"), sheetRow), labelled(t("Label column"), column)), details = dialogButton(t("Details...")), newLabel = dialogButton(t("New Label...")), remove = dialogButton(t("Delete label")), productActions = document.createElement("div");
  productActions.className = "dve-mailings-pager", productActions.append(details, newLabel, remove);
  let listed = [], customLabels = () => readCustomLabels(engine.parseCustomLabels), selected = () => listed.find((option) => option.product === product.value && option.vendor === vendor.value), output = dialogButton(t(merge ? "Create merge template" : "New Document"), true), valid = () => !!selected() && (merge || location.hidden || sheetRow.checkValidity() && column.checkValidity() && sheetRow.value !== "" && column.value !== ""), position = () => {
    let spec = selected();
    spec && (sheetRow.max = String(spec.rows), column.max = String(spec.columns), sheetRow.value = column.value = "1"), output.disabled = !valid(), details.disabled = !spec, remove.disabled = spec?.vendor !== custom;
  }, products = (choose) => {
    if (vendor.value === custom) {
      let term = lower(search.value);
      listed = customLabels().filter((spec) => !term || lower(spec.product).includes(term));
    } else listed = engine.searchLabels(search.value, vendor.value);
    if (product.replaceChildren(
      ...listed.map(
        (spec) => new Option(
          `${spec.product} (${spec.columns} \xD7 ${spec.rows}, ${labelSize(spec)})`,
          spec.product
        )
      )
    ), listed.length) {
      let index = choose ? listed.findIndex((spec) => spec.product === choose) : 0;
      product.selectedIndex = Math.max(0, index);
    } else {
      let none = new Option(t("No matching products"), "");
      none.disabled = true, product.append(none);
    }
    position();
  }, openDetails = (start, kind) => {
    let editing = kind === "details" && start.vendor === custom ? start.product : void 0, editable = kind === "new" || editing !== void 0, taken = new Set(
      customLabels().map(({ product: name }) => lower(name)).filter((name) => editing === void 0 || name !== lower(editing))
    );
    context.nested(
      "Label Details",
      (nested) => labelDetailsDialog(nested, engine, context.locale, {
        start: engine.labelDimensions(start, kind === "new" ? "" : start.product),
        unit: context.locale === "en" ? "in" : "cm",
        editable,
        taken,
        save: (spec) => {
          let kept = customLabels().filter(
            ({ product: name }) => editing === void 0 || lower(name) !== lower(editing)
          );
          writeCustomLabels([...kept, spec]), vendor.value = custom, search.value = "", products(spec.product), product.focus();
        }
      })
    );
  };
  details.addEventListener("click", () => {
    let spec = selected();
    spec && openDetails(spec, "details");
  }), newLabel.addEventListener("click", () => {
    let start = selected() ?? engine.searchLabels("", engine.labelVendors[0])[0];
    start && openDetails(start, "new");
  }), remove.addEventListener("click", () => {
    let spec = selected();
    spec?.vendor === custom && (writeCustomLabels(
      customLabels().filter(({ product: name }) => lower(name) !== lower(spec.product))
    ), products(), product.focus());
  }), vendor.addEventListener("change", () => products()), search.addEventListener("input", () => products()), product.addEventListener("change", position), dialog.content.append(
    labelled(t("Label vendor"), vendor),
    labelled(t("Find a product number"), search),
    labelled(t("Product number"), product),
    productActions
  ), merge || (location.hidden = true, dialog.content.append(
    labelled(t("Label text"), text),
    labelled(t("Label output"), mode),
    location
  )), products(), mode.addEventListener("change", () => {
    location.hidden = mode.value !== "single", output.disabled = !valid();
  });
  for (let input of [sheetRow, column])
    input.addEventListener("input", () => output.disabled = !valid());
  output.addEventListener("click", () => {
    let spec = selected();
    !spec || !valid() || (dialog.close(), apply({
      product: spec.product,
      vendor: spec.vendor,
      ...spec.vendor === custom && { spec },
      ...!merge && { text: text.value },
      ...!merge && mode.value === "single" && {
        single: { row: sheetRow.valueAsNumber, column: column.valueAsNumber }
      }
    }));
  }), dialog.actions(output);
}

// src/docx/mailings/controller.ts
var MailingsController = class {
  constructor(core) {
    this.core = core;
    this.projection = new MailingsProjection(core);
  }
  core;
  source;
  selection = allRecipients();
  recipients = { records: [], fields: [] };
  record = 1;
  preview = false;
  highlight = false;
  busy = false;
  epoch = 0;
  dialog;
  projection;
  get state() {
    return {
      count: this.recipients.records.length,
      record: this.record,
      hasFields: !!this.source?.fields?.length,
      hasSource: !!this.source,
      preview: this.preview,
      highlight: this.highlight,
      busy: this.busy
    };
  }
  disconnect() {
    this.epoch++, this.busy = false, this.dialog?.close(), this.dialog = void 0, this.stopPreview();
  }
  stopPreview() {
    this.preview && (this.preview = false, this.projection.stop(), syncMailingsRibbon(this.core));
  }
  /** The ribbon control that ran the current command, which its dialogs give focus back to. */
  opener;
  run(key, opener) {
    if (mailingsReason(this.core, key)) return;
    this.opener = opener;
    let { core } = this, { locale } = core, fields = this.source?.fields ?? [], mappings = core.model.mailMerge?.fieldMappings ?? [], insert = (runs) => {
      if (mailingsReason(core, key) || !runs.length) return;
      let view = core.view;
      if (!view?.editable) return;
      let { $from, $to } = view.state.selection;
      if (!$from.sameParent($to) || !$from.parent.inlineContent) return;
      let fragment = Fragment.fromArray(runs.flatMap((run) => runToInlineNodes(run)));
      view.dispatch(
        closeHistory(view.state.tr).replaceSelection(new Slice(fragment, 0, 0)).scrollIntoView()
      ), focusView(view);
    };
    switch (key) {
      case "start":
        this.show(
          "Start Mail Merge",
          (dialog) => startDialog(
            dialog,
            locale,
            core.model.mailMerge?.mainDocumentType,
            emptyBody(core),
            (type) => this.start(type)
          )
        );
        break;
      case "envelopes":
        this.openEnvelope(false);
        break;
      case "labels":
        this.openLabelSheet(false);
        break;
      case "updateLabels":
        withStationery(core, key, ({ updateLabels }) => {
          let next = updateLabels(core.model);
          next === core.model ? this.show("Update Labels", labelUpdateIssue) : applyDocument(core, next);
        });
        break;
      case "source":
        this.show(
          "Select Recipients",
          (dialog) => sourceDialog(dialog, core.mailMergeDataSource, (file) => {
            if (mailingsReason(core, key)) return;
            let provider = core.mailMergeDataSource, read = file ? () => readLocalRecipients(file) : provider && (async () => snapshotRecipients(await provider.read()));
            read && this.operation(
              "Select Recipients",
              "The recipient source could not be read. Use at most 100,000 rows, 255 columns and a 32 MiB file (20 MiB for a workbook).",
              async (current) => {
                let data = await read();
                current() && (this.source = data, this.select(allRecipients()));
              }
            );
          })
        );
        break;
      case "recipients": {
        let source = this.source;
        source && this.show(
          "Edit Recipient List",
          (dialog) => editRecipientList(dialog, locale, source, this.selection, (settings) => {
            mailingsReason(core, key) || this.select(settings);
          })
        );
        break;
      }
      case "highlight":
        this.highlight = !this.highlight, core.element.toggleAttribute("data-highlight-merge-fields", this.highlight);
        break;
      case "field":
        this.show("Insert Merge Field", (dialog) => fieldDialog(dialog, locale, fields, insert));
        break;
      case "match":
        this.show(
          "Match Fields",
          (dialog) => matchFieldsDialog(dialog, locale, fields, mappings, (fieldMappings) => {
            mailingsReason(core, key) || this.applySettings({ ...core.model.mailMerge, fieldMappings });
          })
        );
        break;
      case "address":
      case "greeting":
        this.show(
          key === "address" ? "Address Block" : "Greeting Line",
          (dialog) => nativeFieldDialog(dialog, locale, key, fields, mappings, insert)
        );
        break;
      case "rules":
        this.show("Rules", (dialog) => rulesDialog(dialog, locale, fields, insert));
        break;
      case "preview":
        this.preview ? this.stopPreview() : this.showRecord(this.record);
        break;
      case "first":
        this.showRecord(1);
        break;
      case "previous":
        this.showRecord(this.record - 1);
        break;
      case "next":
        this.showRecord(this.record + 1);
        break;
      case "last":
        this.showRecord(this.state.count);
        break;
      case "find":
        this.show(
          "Find Recipient",
          (dialog) => findDialog(dialog, locale, this.recipients, this.preview ? this.record : 0, (record) => {
            mailingsReason(core, key) || this.showRecord(record);
          })
        );
        break;
      case "check":
        this.withinLimit("Check for Errors") && this.show(
          "Check for Errors",
          (dialog) => checkDialog(dialog, checkMailMerge(core.model, this.recipients, { locale }))
        );
        break;
      case "finish":
        this.show(
          "Finish & Merge",
          (dialog) => finishDialog(
            dialog,
            (destination) => {
              mailingsReason(core, key) || !this.withinLimit("Finish & Merge") || this.operation(
                "Finish & Merge",
                "The merge could not be completed.",
                (current) => finishWorkflow(
                  core,
                  this.recipients,
                  destination,
                  (title, build) => this.show(title, build),
                  current,
                  (model) => this.projection.print(model)
                )
              );
            },
            emailUnavailable(core, this.recipients)
          )
        );
    }
    syncMailingsRibbon(core);
  }
  openEnvelope(merge) {
    let { core } = this, key = merge ? "start" : "envelopes";
    withStationery(core, key, ({ addEnvelope, envelopeSizes }) => {
      this.show(
        "Envelopes",
        (dialog) => envelopeDialog(dialog, core.locale, envelopeSizes, (options) => {
          mailingsReason(core, key) || merge && !emptyBody(core) || applyDocument(core, addEnvelope(core.model, options, merge ? "merge" : "prepend"), merge);
        })
      );
    });
  }
  openLabelSheet(merge) {
    let { core } = this, key = merge ? "start" : "labels";
    withStationery(core, key, (engine) => {
      this.show(
        "Labels",
        (dialog) => labelsDialog(
          dialog,
          engine,
          merge,
          (options) => {
            if (mailingsReason(core, key) || merge && !emptyBody(core)) return;
            let sheet = engine.createLabels(options);
            merge ? startLabels(core, sheet) : this.operation(
              "Labels",
              "The label document could not be created.",
              (current) => openLabels(core, sheet, current)
            );
          },
          { locale: core.locale, nested: (title, build) => this.nested(title, build) }
        )
      );
    });
  }
  start(type) {
    let { core } = this;
    mailingsReason(core, "start") || type && type === core.model.mailMerge?.mainDocumentType || (type ? type === "envelopes" && emptyBody(core) ? this.openEnvelope(true) : type === "mailingLabels" && emptyBody(core) ? this.openLabelSheet(true) : (type === "formLetters" || type === "catalog") && this.applySettings({ ...core.model.mailMerge, mainDocumentType: type }) : (this.applySettings(void 0), this.source = void 0, this.select(allRecipients())));
  }
  select(settings) {
    this.stopPreview(), this.selection = settings, this.recipients = this.source ? selectedRecipients(this.source, settings, this.core.locale) : { records: [], fields: [] }, this.record = 1, syncMailingsRibbon(this.core);
  }
  applySettings(mailMerge) {
    let view = this.core.view;
    view?.editable && view.dispatch(closeHistory(view.state.tr).setDocAttribute("mailMerge", mailMerge ?? null));
  }
  showRecord(record) {
    if (!this.withinLimit("Preview Results")) return;
    let { core } = this, result = previewMailMerge(core.model, this.recipients, record, { locale: core.locale });
    this.preview || core.parts.closeOpenStory(false), this.projection.show(result.document, record, this.state.count, result.skipped), this.record = record, this.preview = true, syncMailingsRibbon(core), core.shell.toolbar?.contains(core.element.shadowRoot?.activeElement ?? null) || core.shell.toolbar?.querySelector('[data-mailings="preview"]')?.focus();
  }
  withinLimit(title) {
    return mailMergeWithinWorkLimit(this.core.model, this.recipients) ? true : (this.message(
      title,
      "This merge exceeds the editor size limit. Select fewer recipients or use a smaller template."
    ), false);
  }
  async operation(title, error, run) {
    let { core } = this, epoch = this.epoch, generation = core.loadGeneration, current = () => epoch === this.epoch && generation === core.loadGeneration && core.element.isConnected && core.host.canEditOutsideBody();
    this.busy = true, syncMailingsRibbon(core);
    try {
      await run(current);
    } catch (cause) {
      current() && (this.message(title, error), core.host.reportError(cause));
    } finally {
      epoch === this.epoch && (this.busy = false, syncMailingsRibbon(core));
    }
  }
  message(title, text) {
    this.show(title, (dialog) => {
      dialogMessage(dialog, text), dialog.actions();
    });
  }
  /** A dialog over the open one (Label Details over Labels); closing it leaves that one open. */
  nested(title, build) {
    let { element, locale } = this.core;
    if (!element.shadowRoot) return;
    let dialog = createMailingsDialog(
      element.shadowRoot,
      "Labels",
      locale,
      mailingsText(locale, title)
    );
    build(dialog), dialog.show();
  }
  show(title, build) {
    let { element, locale } = this.core;
    if (!element.shadowRoot) return;
    this.dialog?.close();
    let dialog = createMailingsDialog(element.shadowRoot, title, locale);
    build(dialog), this.dialog = dialog;
    let opener = this.opener;
    dialog.onClose(() => {
      let active = deepActiveElement(document);
      active && active !== document.body || !opener?.isConnected || (opener.focus({ preventScroll: true }), deepActiveElement(document) !== opener && opener.closest(".ribbon-group")?.querySelector(":scope > .ribbon-overflow-button")?.focus({ preventScroll: true }));
    }), dialog.show();
  }
};

export { MailingsController };
