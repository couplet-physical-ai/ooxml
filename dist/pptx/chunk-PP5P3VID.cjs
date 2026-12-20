'use strict';

var chunk2IHRYW64_cjs = require('./chunk-2IHRYW64.cjs');
var chunkAKYE7XND_cjs = require('./chunk-AKYE7XND.cjs');
var chunkXENKDXY6_cjs = require('./chunk-XENKDXY6.cjs');
var i18n = require('ooxml-core/i18n');

// src/ribbon/add-in-icons.ts
function addInIcon(manifest) {
  for (const icon of manifest.icons)
    if (icon.kind === "package" && icon.preview) return icon.preview;
}

// src/ribbon/add-in-dialog-strings.ts
var ADD_IN_DIALOG_STRINGS = {
  "Office Add-ins": [
    "Compl\xE9ments Office",
    "Office-Add-Ins",
    "Complementos de Office",
    "Office \u52A0\u8F7D\u9879",
    "Office \u30A2\u30C9\u30A4\u30F3",
    "Office \uCD94\uAC00 \uAE30\uB2A5"
  ],
  "Admin Managed": [
    "G\xE9r\xE9s par l\u2019administrateur",
    "Vom Administrator verwaltet",
    "Administrados por el administrador",
    "\u7BA1\u7406\u5458\u7BA1\u7406",
    "\u7BA1\u7406\u8005\u304C\u7BA1\u7406",
    "\uAD00\uB9AC\uC790 \uAD00\uB9AC"
  ],
  Store: ["Boutique", "Store", "Tienda", "\u5E94\u7528\u5546\u5E97", "\u30B9\u30C8\u30A2", "\uC2A4\uD1A0\uC5B4"],
  "Search add-ins": [
    "Rechercher des compl\xE9ments",
    "Add-Ins suchen",
    "Buscar complementos",
    "\u641C\u7D22\u52A0\u8F7D\u9879",
    "\u30A2\u30C9\u30A4\u30F3\u3092\u691C\u7D22",
    "\uCD94\uAC00 \uAE30\uB2A5 \uAC80\uC0C9"
  ],
  "Upload My Add-in": [
    "Charger mon compl\xE9ment",
    "Mein Add-In hochladen",
    "Cargar mi complemento",
    "\u4E0A\u4F20\u6211\u7684\u52A0\u8F7D\u9879",
    "\u81EA\u5206\u306E\u30A2\u30C9\u30A4\u30F3\u3092\u30A2\u30C3\u30D7\u30ED\u30FC\u30C9",
    "\uB0B4 \uCD94\uAC00 \uAE30\uB2A5 \uC5C5\uB85C\uB4DC"
  ],
  "No matching add-ins.": [
    "Aucun compl\xE9ment correspondant.",
    "Keine passenden Add-Ins.",
    "No hay complementos que coincidan.",
    "\u6CA1\u6709\u5339\u914D\u7684\u52A0\u8F7D\u9879\u3002",
    "\u4E00\u81F4\u3059\u308B\u30A2\u30C9\u30A4\u30F3\u304C\u3042\u308A\u307E\u305B\u3093\u3002",
    "\uC77C\uCE58\uD558\uB294 \uCD94\uAC00 \uAE30\uB2A5\uC774 \uC5C6\uC2B5\uB2C8\uB2E4."
  ],
  "No add-ins are available in this editor.": [
    "Aucun compl\xE9ment disponible dans cet \xE9diteur.",
    "In diesem Editor sind keine Add-Ins verf\xFCgbar.",
    "No hay complementos disponibles en este editor.",
    "\u6B64\u7F16\u8F91\u5668\u4E2D\u6CA1\u6709\u53EF\u7528\u7684\u52A0\u8F7D\u9879\u3002",
    "\u3053\u306E\u30A8\u30C7\u30A3\u30BF\u30FC\u3067\u5229\u7528\u3067\u304D\u308B\u30A2\u30C9\u30A4\u30F3\u306F\u3042\u308A\u307E\u305B\u3093\u3002",
    "\uC774 \uD3B8\uC9D1\uAE30\uC5D0\uC11C \uC0AC\uC6A9\uD560 \uC218 \uC788\uB294 \uCD94\uAC00 \uAE30\uB2A5\uC774 \uC5C6\uC2B5\uB2C8\uB2E4."
  ],
  "Local add-in installation is unavailable in Visio.": [
    "L\u2019installation de compl\xE9ments locaux est indisponible dans Visio.",
    "Lokale Add-Ins k\xF6nnen in Visio nicht installiert werden.",
    "La instalaci\xF3n de complementos locales no est\xE1 disponible en Visio.",
    "Visio \u4E0D\u652F\u6301\u5B89\u88C5\u672C\u5730\u52A0\u8F7D\u9879\u3002",
    "Visio \u3067\u306F\u30ED\u30FC\u30AB\u30EB \u30A2\u30C9\u30A4\u30F3\u3092\u30A4\u30F3\u30B9\u30C8\u30FC\u30EB\u3067\u304D\u307E\u305B\u3093\u3002",
    "Visio\uC5D0\uC11C\uB294 \uB85C\uCEEC \uCD94\uAC00 \uAE30\uB2A5\uC744 \uC124\uCE58\uD560 \uC218 \uC5C6\uC2B5\uB2C8\uB2E4."
  ],
  "Browse Microsoft Marketplace": [
    "Parcourir Microsoft Marketplace",
    "Microsoft Marketplace durchsuchen",
    "Explorar Microsoft Marketplace",
    "\u6D4F\u89C8 Microsoft Marketplace",
    "Microsoft Marketplace \u3092\u53C2\u7167",
    "Microsoft Marketplace \uCC3E\uC544\uBCF4\uAE30"
  ],
  "Browse add-ins for Microsoft Office. This editor runs add-ins supplied by its host.": [
    "Parcourez les compl\xE9ments pour Microsoft Office. Cet \xE9diteur ex\xE9cute les compl\xE9ments fournis par son h\xF4te.",
    "Suchen Sie nach Add-Ins f\xFCr Microsoft Office. Dieser Editor f\xFChrt vom Host bereitgestellte Add-Ins aus.",
    "Explore los complementos para Microsoft Office. Este editor ejecuta los complementos que proporciona su anfitri\xF3n.",
    "\u6D4F\u89C8\u9002\u7528\u4E8E Microsoft Office \u7684\u52A0\u8F7D\u9879\u3002\u6B64\u7F16\u8F91\u5668\u8FD0\u884C\u7531\u5BBF\u4E3B\u63D0\u4F9B\u7684\u52A0\u8F7D\u9879\u3002",
    "Microsoft Office \u306E\u30A2\u30C9\u30A4\u30F3\u3092\u53C2\u7167\u3057\u307E\u3059\u3002\u3053\u306E\u30A8\u30C7\u30A3\u30BF\u30FC\u306F\u30DB\u30B9\u30C8\u304C\u63D0\u4F9B\u3059\u308B\u30A2\u30C9\u30A4\u30F3\u3092\u5B9F\u884C\u3057\u307E\u3059\u3002",
    "Microsoft Office\uC6A9 \uCD94\uAC00 \uAE30\uB2A5\uC744 \uCC3E\uC544\uBD05\uB2C8\uB2E4. \uC774 \uD3B8\uC9D1\uAE30\uB294 \uD638\uC2A4\uD2B8\uAC00 \uC81C\uACF5\uD558\uB294 \uCD94\uAC00 \uAE30\uB2A5\uC744 \uC2E4\uD589\uD569\uB2C8\uB2E4."
  ],
  "Could not update the add-in.": [
    "Impossible de mettre \xE0 jour le compl\xE9ment.",
    "Das Add-In konnte nicht aktualisiert werden.",
    "No se pudo actualizar el complemento.",
    "\u65E0\u6CD5\u66F4\u65B0\u52A0\u8F7D\u9879\u3002",
    "\u30A2\u30C9\u30A4\u30F3\u3092\u66F4\u65B0\u3067\u304D\u307E\u305B\u3093\u3067\u3057\u305F\u3002",
    "\uCD94\uAC00 \uAE30\uB2A5\uC744 \uC5C5\uB370\uC774\uD2B8\uD558\uC9C0 \uBABB\uD588\uC2B5\uB2C8\uB2E4."
  ],
  "Loading add-ins\u2026": [
    "Chargement des compl\xE9ments\u2026",
    "Add-Ins werden geladen\u2026",
    "Cargando complementos\u2026",
    "\u6B63\u5728\u52A0\u8F7D\u52A0\u8F7D\u9879\u2026",
    "\u30A2\u30C9\u30A4\u30F3\u3092\u8AAD\u307F\u8FBC\u3093\u3067\u3044\u307E\u3059\u2026",
    "\uCD94\uAC00 \uAE30\uB2A5\uC744 \uBD88\uB7EC\uC624\uB294 \uC911\u2026"
  ],
  "Close dialog": [
    "Fermer la bo\xEEte de dialogue",
    "Dialog schlie\xDFen",
    "Cerrar el cuadro de di\xE1logo",
    "\u5173\u95ED\u5BF9\u8BDD\u6846",
    "\u30C0\u30A4\u30A2\u30ED\u30B0\u3092\u9589\u3058\u308B",
    "\uB300\uD654 \uC0C1\uC790 \uB2EB\uAE30"
  ],
  Close: ["Fermer", "Schlie\xDFen", "Cerrar", "\u5173\u95ED", "\u9589\u3058\u308B", "\uB2EB\uAE30"],
  Cancel: ["Annuler", "Abbrechen", "Cancelar", "\u53D6\u6D88", "\u30AD\u30E3\u30F3\u30BB\u30EB", "\uCDE8\uC18C"],
  Install: ["Installer", "Installieren", "Instalar", "\u5B89\u88C5", "\u30A4\u30F3\u30B9\u30C8\u30FC\u30EB", "\uC124\uCE58"],
  Open: ["Ouvrir", "\xD6ffnen", "Abrir", "\u6253\u5F00", "\u958B\u304F", "\uC5F4\uAE30"],
  Remove: ["Supprimer", "Entfernen", "Quitar", "\u5220\u9664", "\u524A\u9664", "\uC81C\uAC70"],
  "My Add-ins": [
    "Mes compl\xE9ments",
    "Meine Add-Ins",
    "Mis complementos",
    "\u6211\u7684\u52A0\u8F7D\u9879",
    "\u30DE\u30A4 \u30A2\u30C9\u30A4\u30F3",
    "\uB0B4 \uCD94\uAC00 \uAE30\uB2A5"
  ]
};

// src/ribbon/add-in-marketplace-strings.ts
var ADD_IN_MARKETPLACE_STRINGS = {
  "{name} installed.": [
    "{name} a \xE9t\xE9 install\xE9.",
    "{name} wurde installiert.",
    "{name} se ha instalado.",
    "\u5DF2\u5B89\u88C5 {name}\u3002",
    "{name} \u3092\u30A4\u30F3\u30B9\u30C8\u30FC\u30EB\u3057\u307E\u3057\u305F\u3002",
    "{name} \uC124\uCE58\uB97C \uC644\uB8CC\uD588\uC2B5\uB2C8\uB2E4."
  ],
  "This editor cannot add commands to built-in ribbon tabs.": [
    "Cet \xE9diteur ne peut pas ajouter de commandes aux onglets int\xE9gr\xE9s du ruban.",
    "Dieser Editor kann integrierten Men\xFCbandregisterkarten keine Befehle hinzuf\xFCgen.",
    "Este editor no puede agregar comandos a las pesta\xF1as integradas de la cinta.",
    "\u6B64\u7F16\u8F91\u5668\u65E0\u6CD5\u5C06\u547D\u4EE4\u6DFB\u52A0\u5230\u5185\u7F6E\u529F\u80FD\u533A\u9009\u9879\u5361\u3002",
    "\u3053\u306E\u30A8\u30C7\u30A3\u30BF\u30FC\u3067\u306F\u7D44\u307F\u8FBC\u307F\u306E\u30EA\u30DC\u30F3 \u30BF\u30D6\u306B\u30B3\u30DE\u30F3\u30C9\u3092\u8FFD\u52A0\u3067\u304D\u307E\u305B\u3093\u3002",
    "\uC774 \uD3B8\uC9D1\uAE30\uB294 \uAE30\uBCF8 \uB9AC\uBCF8 \uD0ED\uC5D0 \uBA85\uB839\uC744 \uCD94\uAC00\uD560 \uC218 \uC5C6\uC2B5\uB2C8\uB2E4."
  ],
  "Function commands": [
    "Commandes de fonction",
    "Funktionsbefehle",
    "Comandos de funci\xF3n",
    "\u51FD\u6570\u547D\u4EE4",
    "\u95A2\u6570\u30B3\u30DE\u30F3\u30C9",
    "\uD568\uC218 \uBA85\uB839"
  ],
  "Built-in ribbon tab placement": [
    "Placement dans les onglets int\xE9gr\xE9s du ruban",
    "Platzierung auf integrierten Men\xFCbandregisterkarten",
    "Ubicaci\xF3n en pesta\xF1as integradas de la cinta",
    "\u5185\u7F6E\u529F\u80FD\u533A\u9009\u9879\u5361\u5E03\u5C40",
    "\u7D44\u307F\u8FBC\u307F\u306E\u30EA\u30DC\u30F3 \u30BF\u30D6\u3078\u306E\u914D\u7F6E",
    "\uAE30\uBCF8 \uB9AC\uBCF8 \uD0ED \uBC30\uCE58"
  ],
  "Automatic task panes": [
    "Volets automatiques",
    "Automatische Aufgabenbereiche",
    "Paneles de tareas autom\xE1ticos",
    "\u81EA\u52A8\u4EFB\u52A1\u7A97\u683C",
    "\u81EA\u52D5\u4F5C\u696D\u30A6\u30A3\u30F3\u30C9\u30A6",
    "\uC790\uB3D9 \uC791\uC5C5\uCC3D"
  ],
  "Microsoft sign-in": [
    "Connexion \xE0 Microsoft",
    "Microsoft-Anmeldung",
    "Inicio de sesi\xF3n de Microsoft",
    "Microsoft \u767B\u5F55",
    "Microsoft \u30B5\u30A4\u30F3\u30A4\u30F3",
    "Microsoft \uB85C\uADF8\uC778"
  ],
  "Context menus": [
    "Menus contextuels",
    "Kontextmen\xFCs",
    "Men\xFAs contextuales",
    "\u4E0A\u4E0B\u6587\u83DC\u5355",
    "\u30B3\u30F3\u30C6\u30AD\u30B9\u30C8 \u30E1\u30CB\u30E5\u30FC",
    "\uC0C1\uD669\uC5D0 \uB9DE\uB294 \uBA54\uB274"
  ],
  "Toggle commands": [
    "Commandes \xE0 bascule",
    "Umschaltbefehle",
    "Comandos de alternancia",
    "\u5207\u6362\u547D\u4EE4",
    "\u5207\u308A\u66FF\u3048\u30B3\u30DE\u30F3\u30C9",
    "\uC804\uD658 \uBA85\uB839"
  ],
  "Shared runtimes": [
    "Environnements d\u2019ex\xE9cution partag\xE9s",
    "Gemeinsame Laufzeitumgebungen",
    "Entornos de ejecuci\xF3n compartidos",
    "\u5171\u4EAB\u8FD0\u884C\u65F6",
    "\u5171\u6709\u30E9\u30F3\u30BF\u30A4\u30E0",
    "\uACF5\uC720 \uB7F0\uD0C0\uC784"
  ],
  "Mobile add-ins": [
    "Compl\xE9ments mobiles",
    "Mobile Add-Ins",
    "Complementos m\xF3viles",
    "\u79FB\u52A8\u52A0\u8F7D\u9879",
    "\u30E2\u30D0\u30A4\u30EB \u30A2\u30C9\u30A4\u30F3",
    "\uBAA8\uBC14\uC77C \uCD94\uAC00 \uAE30\uB2A5"
  ],
  "Dynamic ribbon commands": [
    "Commandes dynamiques du ruban",
    "Dynamische Men\xFCbandbefehle",
    "Comandos din\xE1micos de la cinta",
    "\u52A8\u6001\u529F\u80FD\u533A\u547D\u4EE4",
    "\u52D5\u7684\u306A\u30EA\u30DC\u30F3 \u30B3\u30DE\u30F3\u30C9",
    "\uB3D9\uC801 \uB9AC\uBCF8 \uBA85\uB839"
  ],
  "Manifest version overrides": [
    "Remplacements de version du manifeste",
    "\xDCberschreibungen der Manifestversion",
    "Invalidaciones de versi\xF3n del manifiesto",
    "\u6E05\u5355\u7248\u672C\u66FF\u4EE3",
    "\u30DE\u30CB\u30D5\u30A7\u30B9\u30C8\u306E\u30D0\u30FC\u30B8\u30E7\u30F3 \u30AA\u30FC\u30D0\u30FC\u30E9\u30A4\u30C9",
    "\uB9E4\uB2C8\uD398\uC2A4\uD2B8 \uBC84\uC804 \uC7AC\uC815\uC758"
  ],
  "Icon preview": [
    "Aper\xE7u de l\u2019ic\xF4ne",
    "Symbolvorschau",
    "Vista previa del icono",
    "\u56FE\u6807\u9884\u89C8",
    "\u30A2\u30A4\u30B3\u30F3\u306E\u30D7\u30EC\u30D3\u30E5\u30FC",
    "\uC544\uC774\uCF58 \uBBF8\uB9AC \uBCF4\uAE30"
  ],
  "Icon preview unavailable": [
    "Aper\xE7u de l\u2019ic\xF4ne indisponible",
    "Symbolvorschau nicht verf\xFCgbar",
    "Vista previa del icono no disponible",
    "\u56FE\u6807\u9884\u89C8\u4E0D\u53EF\u7528",
    "\u30A2\u30A4\u30B3\u30F3\u306E\u30D7\u30EC\u30D3\u30E5\u30FC\u3092\u5229\u7528\u3067\u304D\u307E\u305B\u3093",
    "\uC544\uC774\uCF58 \uBBF8\uB9AC \uBCF4\uAE30\uB97C \uC0AC\uC6A9\uD560 \uC218 \uC5C6\uC74C"
  ],
  "Resize add-in pane": [
    "Redimensionner le volet du compl\xE9ment",
    "Add-In-Bereich vergr\xF6\xDFern oder verkleinern",
    "Cambiar el tama\xF1o del panel del complemento",
    "\u8C03\u6574\u52A0\u8F7D\u9879\u7A97\u683C\u5927\u5C0F",
    "\u30A2\u30C9\u30A4\u30F3 \u30A6\u30A3\u30F3\u30C9\u30A6\u306E\u30B5\u30A4\u30BA\u3092\u5909\u66F4",
    "\uCD94\uAC00 \uAE30\uB2A5 \uCC3D \uD06C\uAE30 \uC870\uC815"
  ],
  "The host must enforce a frame policy to run add-ins.": [
    "L\u2019h\xF4te doit appliquer une politique de cadres pour ex\xE9cuter les compl\xE9ments.",
    "Der Host muss zum Ausf\xFChren von Add-Ins eine Frame-Richtlinie durchsetzen.",
    "El anfitri\xF3n debe aplicar una pol\xEDtica de marcos para ejecutar complementos.",
    "\u5BBF\u4E3B\u5FC5\u987B\u5F3A\u5236\u5B9E\u65BD\u6846\u67B6\u7B56\u7565\u624D\u80FD\u8FD0\u884C\u52A0\u8F7D\u9879\u3002",
    "\u30A2\u30C9\u30A4\u30F3\u3092\u5B9F\u884C\u3059\u308B\u306B\u306F\u3001\u30DB\u30B9\u30C8\u304C\u30D5\u30EC\u30FC\u30E0 \u30DD\u30EA\u30B7\u30FC\u3092\u9069\u7528\u3059\u308B\u5FC5\u8981\u304C\u3042\u308A\u307E\u3059\u3002",
    "\uCD94\uAC00 \uAE30\uB2A5\uC744 \uC2E4\uD589\uD558\uB824\uBA74 \uD638\uC2A4\uD2B8\uAC00 \uD504\uB808\uC784 \uC815\uCC45\uC744 \uC801\uC6A9\uD574\uC57C \uD569\uB2C8\uB2E4."
  ],
  "Save this add-in in host preferences.": [
    "Enregistrer ce compl\xE9ment dans les pr\xE9f\xE9rences de l\u2019h\xF4te.",
    "Dieses Add-In in den Host-Einstellungen speichern.",
    "Guardar este complemento en las preferencias del anfitri\xF3n.",
    "\u5C06\u6B64\u52A0\u8F7D\u9879\u4FDD\u5B58\u5230\u5BBF\u4E3B\u9996\u9009\u9879\u3002",
    "\u3053\u306E\u30A2\u30C9\u30A4\u30F3\u3092\u30DB\u30B9\u30C8\u306E\u8A2D\u5B9A\u306B\u4FDD\u5B58\u3057\u307E\u3059\u3002",
    "\uC774 \uCD94\uAC00 \uAE30\uB2A5\uC744 \uD638\uC2A4\uD2B8 \uAE30\uBCF8 \uC124\uC815\uC5D0 \uC800\uC7A5\uD569\uB2C8\uB2E4."
  ],
  "Install for this editor session.": [
    "Installer pour cette session.",
    "F\xFCr diese Editorsitzung installieren.",
    "Instalar para esta sesi\xF3n.",
    "\u4E3A\u6B64\u7F16\u8F91\u5668\u4F1A\u8BDD\u5B89\u88C5\u3002",
    "\u3053\u306E\u30BB\u30C3\u30B7\u30E7\u30F3\u306B\u30A4\u30F3\u30B9\u30C8\u30FC\u30EB\u3057\u307E\u3059\u3002",
    "\uC774 \uD3B8\uC9D1\uAE30 \uC138\uC158\uC5D0 \uC124\uCE58\uD569\uB2C8\uB2E4."
  ],
  "This add-in runs only when opened.": [
    "Ce compl\xE9ment s\u2019ex\xE9cute \xE0 l\u2019ouverture.",
    "Dieses Add-In wird erst beim \xD6ffnen ausgef\xFChrt.",
    "Este complemento solo se ejecuta al abrirlo.",
    "\u6B64\u52A0\u8F7D\u9879\u4EC5\u5728\u6253\u5F00\u65F6\u8FD0\u884C\u3002",
    "\u3053\u306E\u30A2\u30C9\u30A4\u30F3\u306F\u958B\u3044\u305F\u3068\u304D\u306B\u3060\u3051\u5B9F\u884C\u3055\u308C\u307E\u3059\u3002",
    "\uC774 \uCD94\uAC00 \uAE30\uB2A5\uC740 \uC5F4 \uB54C\uB9CC \uC2E4\uD589\uB429\uB2C8\uB2E4."
  ],
  "Content add-ins are unavailable in this editor.": [
    "Les compl\xE9ments de contenu sont indisponibles dans cet \xE9diteur.",
    "Inhalts-Add-Ins sind in diesem Editor nicht verf\xFCgbar.",
    "Los complementos de contenido no est\xE1n disponibles en este editor.",
    "\u6B64\u7F16\u8F91\u5668\u4E0D\u652F\u6301\u5185\u5BB9\u52A0\u8F7D\u9879\u3002",
    "\u3053\u306E\u30A8\u30C7\u30A3\u30BF\u30FC\u3067\u306F\u30B3\u30F3\u30C6\u30F3\u30C4 \u30A2\u30C9\u30A4\u30F3\u3092\u4F7F\u7528\u3067\u304D\u307E\u305B\u3093\u3002",
    "\uC774 \uD3B8\uC9D1\uAE30\uC5D0\uC11C\uB294 \uCF58\uD150\uCE20 \uCD94\uAC00 \uAE30\uB2A5\uC744 \uC0AC\uC6A9\uD560 \uC218 \uC5C6\uC2B5\uB2C8\uB2E4."
  ],
  "Could not load saved add-ins.": [
    "Impossible de charger les compl\xE9ments enregistr\xE9s.",
    "Gespeicherte Add-Ins konnten nicht geladen werden.",
    "No se pudieron cargar los complementos guardados.",
    "\u65E0\u6CD5\u52A0\u8F7D\u5DF2\u4FDD\u5B58\u7684\u52A0\u8F7D\u9879\u3002",
    "\u4FDD\u5B58\u6E08\u307F\u306E\u30A2\u30C9\u30A4\u30F3\u3092\u8AAD\u307F\u8FBC\u3081\u307E\u305B\u3093\u3067\u3057\u305F\u3002",
    "\uC800\uC7A5\uB41C \uCD94\uAC00 \uAE30\uB2A5\uC744 \uBD88\uB7EC\uC624\uC9C0 \uBABB\uD588\uC2B5\uB2C8\uB2E4."
  ],
  "Add-in details": [
    "D\xE9tails du compl\xE9ment",
    "Add-In-Details",
    "Detalles del complemento",
    "\u52A0\u8F7D\u9879\u8BE6\u60C5",
    "\u30A2\u30C9\u30A4\u30F3\u306E\u8A73\u7D30",
    "\uCD94\uAC00 \uAE30\uB2A5 \uC138\uBD80 \uC815\uBCF4"
  ],
  "Open the task pane from its ribbon command.": [
    "Ouvrez le volet Office \xE0 partir de sa commande dans le ruban.",
    "\xD6ffnen Sie den Aufgabenbereich \xFCber den zugeh\xF6rigen Men\xFCbandbefehl.",
    "Abra el panel de tareas con su comando en la cinta.",
    "\u8BF7\u901A\u8FC7\u529F\u80FD\u533A\u4E2D\u7684\u547D\u4EE4\u6253\u5F00\u4EFB\u52A1\u7A97\u683C\u3002",
    "\u30EA\u30DC\u30F3\u306E\u30B3\u30DE\u30F3\u30C9\u304B\u3089\u4F5C\u696D\u30A6\u30A3\u30F3\u30C9\u30A6\u3092\u958B\u3044\u3066\u304F\u3060\u3055\u3044\u3002",
    "\uB9AC\uBCF8 \uBA85\uB839\uC744 \uC0AC\uC6A9\uD558\uC5EC \uC791\uC5C5\uCC3D\uC744 \uC5EC\uC138\uC694."
  ],
  "This add-in has no compatible task pane.": [
    "Ce compl\xE9ment ne fournit aucun volet compatible.",
    "Dieses Add-In hat keinen kompatiblen Aufgabenbereich.",
    "Este complemento no tiene un panel de tareas compatible.",
    "\u6B64\u52A0\u8F7D\u9879\u6CA1\u6709\u517C\u5BB9\u7684\u4EFB\u52A1\u7A97\u683C\u3002",
    "\u3053\u306E\u30A2\u30C9\u30A4\u30F3\u306B\u5BFE\u5FDC\u3059\u308B\u4F5C\u696D\u30A6\u30A3\u30F3\u30C9\u30A6\u306F\u3042\u308A\u307E\u305B\u3093\u3002",
    "\uC774 \uCD94\uAC00 \uAE30\uB2A5\uC5D0\uB294 \uD638\uD658\uB418\uB294 \uC791\uC5C5\uCC3D\uC774 \uC5C6\uC2B5\uB2C8\uB2E4."
  ],
  "Microsoft sign-in and access tokens are unavailable.": [
    "La connexion \xE0 Microsoft et les jetons d\u2019acc\xE8s sont indisponibles.",
    "Microsoft-Anmeldung und Zugriffstoken sind nicht verf\xFCgbar.",
    "El inicio de sesi\xF3n de Microsoft y los tokens de acceso no est\xE1n disponibles.",
    "Microsoft \u767B\u5F55\u548C\u8BBF\u95EE\u4EE4\u724C\u4E0D\u53EF\u7528\u3002",
    "Microsoft \u30B5\u30A4\u30F3\u30A4\u30F3\u3068\u30A2\u30AF\u30BB\u30B9\u30C8\u30FC\u30AF\u30F3\u306F\u5229\u7528\u3067\u304D\u307E\u305B\u3093\u3002",
    "Microsoft \uB85C\uADF8\uC778\uACFC \uC561\uC138\uC2A4 \uD1A0\uD070\uC744 \uC0AC\uC6A9\uD560 \uC218 \uC5C6\uC2B5\uB2C8\uB2E4."
  ],
  "The host has not approved this task pane origin.": [
    "L\u2019h\xF4te n\u2019a pas approuv\xE9 l\u2019origine de ce volet.",
    "Der Host hat den Ursprung dieses Aufgabenbereichs nicht zugelassen.",
    "El anfitri\xF3n no ha aprobado el origen de este panel de tareas.",
    "\u5BBF\u4E3B\u5C1A\u672A\u6279\u51C6\u6B64\u4EFB\u52A1\u7A97\u683C\u7684\u6765\u6E90\u3002",
    "\u30DB\u30B9\u30C8\u306F\u3053\u306E\u4F5C\u696D\u30A6\u30A3\u30F3\u30C9\u30A6\u306E\u30AA\u30EA\u30B8\u30F3\u3092\u627F\u8A8D\u3057\u3066\u3044\u307E\u305B\u3093\u3002",
    "\uD638\uC2A4\uD2B8\uC5D0\uC11C \uC774 \uC791\uC5C5\uCC3D\uC758 \uC6D0\uBCF8\uC744 \uC2B9\uC778\uD558\uC9C0 \uC54A\uC558\uC2B5\uB2C8\uB2E4."
  ],
  "The add-in did not connect to this editor.": [
    "Le compl\xE9ment ne s\u2019est pas connect\xE9 \xE0 cet \xE9diteur.",
    "Das Add-In konnte keine Verbindung mit diesem Editor herstellen.",
    "El complemento no se conect\xF3 a este editor.",
    "\u52A0\u8F7D\u9879\u672A\u80FD\u8FDE\u63A5\u5230\u6B64\u7F16\u8F91\u5668\u3002",
    "\u30A2\u30C9\u30A4\u30F3\u306F\u3053\u306E\u30A8\u30C7\u30A3\u30BF\u30FC\u306B\u63A5\u7D9A\u3067\u304D\u307E\u305B\u3093\u3067\u3057\u305F\u3002",
    "\uCD94\uAC00 \uAE30\uB2A5\uC774 \uC774 \uD3B8\uC9D1\uAE30\uC5D0 \uC5F0\uACB0\uB418\uC9C0 \uC54A\uC558\uC2B5\uB2C8\uB2E4."
  ],
  "The add-in navigated away and was disconnected.": [
    "Le compl\xE9ment a chang\xE9 de page et a \xE9t\xE9 d\xE9connect\xE9.",
    "Das Add-In hat die Seite gewechselt und wurde getrennt.",
    "El complemento cambi\xF3 de p\xE1gina y se desconect\xF3.",
    "\u52A0\u8F7D\u9879\u5BFC\u822A\u5230\u4E86\u5176\u4ED6\u9875\u9762\uFF0C\u8FDE\u63A5\u5DF2\u65AD\u5F00\u3002",
    "\u30A2\u30C9\u30A4\u30F3\u304C\u5225\u306E\u30DA\u30FC\u30B8\u306B\u79FB\u52D5\u3057\u305F\u305F\u3081\u5207\u65AD\u3055\u308C\u307E\u3057\u305F\u3002",
    "\uCD94\uAC00 \uAE30\uB2A5\uC774 \uB2E4\uB978 \uD398\uC774\uC9C0\uB85C \uC774\uB3D9\uD558\uC5EC \uC5F0\uACB0\uC774 \uB04A\uC5B4\uC84C\uC2B5\uB2C8\uB2E4."
  ],
  "Supported hosts": [
    "H\xF4tes pris en charge",
    "Unterst\xFCtzte Hosts",
    "Aplicaciones compatibles",
    "\u652F\u6301\u7684\u4E3B\u673A",
    "\u5BFE\u5FDC\u30DB\u30B9\u30C8",
    "\uC9C0\uC6D0 \uD638\uC2A4\uD2B8"
  ],
  Requirements: [
    "Configuration requise",
    "Anforderungen",
    "Requisitos",
    "\u8981\u6C42",
    "\u8981\u4EF6",
    "\uC694\uAD6C \uC0AC\uD56D"
  ],
  Icons: ["Ic\xF4nes", "Symbole", "Iconos", "\u56FE\u6807", "\u30A2\u30A4\u30B3\u30F3", "\uC544\uC774\uCF58"],
  "Add from Marketplace link": [
    "Ajouter depuis un lien Marketplace",
    "\xDCber Marketplace-Link hinzuf\xFCgen",
    "Agregar desde un v\xEDnculo de Marketplace",
    "\u901A\u8FC7 Marketplace \u94FE\u63A5\u6DFB\u52A0",
    "Marketplace \u306E\u30EA\u30F3\u30AF\u304B\u3089\u8FFD\u52A0",
    "Marketplace \uB9C1\uD06C\uC5D0\uC11C \uCD94\uAC00"
  ],
  "Review add-in": [
    "Examiner le compl\xE9ment",
    "Add-In pr\xFCfen",
    "Revisar el complemento",
    "\u67E5\u770B\u52A0\u8F7D\u9879",
    "\u30A2\u30C9\u30A4\u30F3\u3092\u78BA\u8A8D",
    "\uCD94\uAC00 \uAE30\uB2A5 \uAC80\uD1A0"
  ],
  "Enter a Microsoft Marketplace link or asset ID.": [
    "Saisissez un lien Microsoft Marketplace ou un ID de ressource.",
    "Geben Sie einen Microsoft Marketplace-Link oder eine Asset-ID ein.",
    "Escribe un v\xEDnculo de Microsoft Marketplace o un identificador de recurso.",
    "\u8BF7\u8F93\u5165 Microsoft Marketplace \u94FE\u63A5\u6216\u8D44\u4EA7 ID\u3002",
    "Microsoft Marketplace \u306E\u30EA\u30F3\u30AF\u307E\u305F\u306F\u30A2\u30BB\u30C3\u30C8 ID \u3092\u5165\u529B\u3057\u3066\u304F\u3060\u3055\u3044\u3002",
    "Microsoft Marketplace \uB9C1\uD06C \uB610\uB294 \uC790\uC0B0 ID\uB97C \uC785\uB825\uD558\uC138\uC694."
  ]
};

// src/ribbon/add-in-local-strings.ts
var locales = ["fr", "de", "es", "zh-CN", "ja", "ko"];
var messages = new Map([
  ...Object.entries(ADD_IN_DIALOG_STRINGS),
  ...Object.entries(ADD_IN_MARKETPLACE_STRINGS),
  [
    "Choose a local add-in file",
    [
      "Choisir un fichier de compl\xE9ment local",
      "Lokale Add-In-Datei ausw\xE4hlen",
      "Elegir un archivo de complemento local",
      "\u9009\u62E9\u672C\u5730\u52A0\u8F7D\u9879\u6587\u4EF6",
      "\u30ED\u30FC\u30AB\u30EB\u306E\u30A2\u30C9\u30A4\u30F3 \u30D5\u30A1\u30A4\u30EB\u3092\u9078\u629E",
      "\uB85C\uCEEC \uCD94\uAC00 \uAE30\uB2A5 \uD30C\uC77C \uC120\uD0DD"
    ]
  ],
  [
    "Installed for this editor. Running add-ins is unavailable.",
    [
      "Install\xE9 pour cet \xE9diteur. L\u2019ex\xE9cution des compl\xE9ments est indisponible.",
      "F\xFCr diesen Editor installiert. Add-Ins k\xF6nnen derzeit nicht ausgef\xFChrt werden.",
      "Instalado para este editor. No se pueden ejecutar complementos.",
      "\u5DF2\u4E3A\u6B64\u7F16\u8F91\u5668\u5B89\u88C5\u3002\u6682\u65F6\u65E0\u6CD5\u8FD0\u884C\u52A0\u8F7D\u9879\u3002",
      "\u3053\u306E\u30A8\u30C7\u30A3\u30BF\u30FC\u306B\u30A4\u30F3\u30B9\u30C8\u30FC\u30EB\u6E08\u307F\u3067\u3059\u3002\u30A2\u30C9\u30A4\u30F3\u306F\u5B9F\u884C\u3067\u304D\u307E\u305B\u3093\u3002",
      "\uC774 \uD3B8\uC9D1\uAE30\uC5D0 \uC124\uCE58\uB418\uC5C8\uC2B5\uB2C8\uB2E4. \uCD94\uAC00 \uAE30\uB2A5\uC744 \uC2E4\uD589\uD560 \uC218 \uC5C6\uC2B5\uB2C8\uB2E4."
    ]
  ],
  [
    "Declared publisher",
    [
      "\xC9diteur d\xE9clar\xE9",
      "Angegebener Herausgeber",
      "Editor declarado",
      "\u58F0\u660E\u7684\u53D1\u5E03\u8005",
      "\u7533\u544A\u3055\u308C\u305F\u767A\u884C\u5143",
      "\uBA85\uC2DC\uB41C \uAC8C\uC2DC\uC790"
    ]
  ],
  [
    "Origins this add-in may load",
    [
      "Origines que ce compl\xE9ment peut charger",
      "Quellen, von denen dieses Add-In Inhalte laden kann",
      "Or\xEDgenes desde los que este complemento puede cargar contenido",
      "\u6B64\u52A0\u8F7D\u9879\u53EF\u80FD\u4ECE\u4EE5\u4E0B\u6765\u6E90\u52A0\u8F7D\u5185\u5BB9",
      "\u3053\u306E\u30A2\u30C9\u30A4\u30F3\u304C\u8AAD\u307F\u8FBC\u3080\u53EF\u80FD\u6027\u306E\u3042\u308B\u30AA\u30EA\u30B8\u30F3",
      "\uC774 \uCD94\uAC00 \uAE30\uB2A5\uC774 \uCF58\uD150\uCE20\uB97C \uBD88\uB7EC\uC62C \uC218 \uC788\uB294 \uC6D0\uBCF8"
    ]
  ],
  [
    "Review add-in permissions",
    [
      "V\xE9rifier les autorisations du compl\xE9ment",
      "Add-In-Berechtigungen pr\xFCfen",
      "Revisar los permisos del complemento",
      "\u5BA1\u6838\u52A0\u8F7D\u9879\u6743\u9650",
      "\u30A2\u30C9\u30A4\u30F3\u306E\u30A2\u30AF\u30BB\u30B9\u8A31\u53EF\u3092\u78BA\u8A8D",
      "\uCD94\uAC00 \uAE30\uB2A5 \uAD8C\uD55C \uAC80\uD1A0"
    ]
  ],
  [
    "This add-in requests:",
    [
      "Ce compl\xE9ment demande les autorisations suivantes :",
      "Dieses Add-In fordert Folgendes an:",
      "Este complemento solicita:",
      "\u6B64\u52A0\u8F7D\u9879\u8BF7\u6C42\uFF1A",
      "\u3053\u306E\u30A2\u30C9\u30A4\u30F3\u306F\u6B21\u306E\u30A2\u30AF\u30BB\u30B9\u8A31\u53EF\u3092\u8981\u6C42\u3057\u307E\u3059\u3002",
      "\uC774 \uCD94\uAC00 \uAE30\uB2A5\uC774 \uB2E4\uC74C \uAD8C\uD55C\uC744 \uC694\uCCAD\uD569\uB2C8\uB2E4."
    ]
  ],
  [
    "Use add-in settings and check the active document view",
    [
      "Utiliser les param\xE8tres du compl\xE9ment et consulter l\u2019affichage actif du document",
      "Add-In-Einstellungen verwenden und die aktive Dokumentansicht pr\xFCfen",
      "Usar la configuraci\xF3n del complemento y consultar la vista activa del documento",
      "\u4F7F\u7528\u52A0\u8F7D\u9879\u8BBE\u7F6E\u5E76\u67E5\u770B\u5F53\u524D\u6587\u6863\u89C6\u56FE",
      "\u30A2\u30C9\u30A4\u30F3\u306E\u8A2D\u5B9A\u3092\u4F7F\u7528\u3057\u3001\u6587\u66F8\u306E\u73FE\u5728\u306E\u8868\u793A\u30E2\u30FC\u30C9\u3092\u78BA\u8A8D\u3059\u308B",
      "\uCD94\uAC00 \uAE30\uB2A5 \uC124\uC815\uC744 \uC0AC\uC6A9\uD558\uACE0 \uD604\uC7AC \uBB38\uC11C \uBCF4\uAE30\uB97C \uD655\uC778"
    ]
  ],
  [
    "Read this document",
    [
      "Lire ce document",
      "Dieses Dokument lesen",
      "Leer este documento",
      "\u8BFB\u53D6\u6B64\u6587\u6863",
      "\u3053\u306E\u6587\u66F8\u3092\u8AAD\u307F\u53D6\u308B",
      "\uC774 \uBB38\uC11C \uC77D\uAE30"
    ]
  ],
  [
    "Read and obtain a full copy of this document",
    [
      "Lire ce document et en obtenir une copie compl\xE8te",
      "Dieses Dokument lesen und eine vollst\xE4ndige Kopie abrufen",
      "Leer y obtener una copia completa de este documento",
      "\u8BFB\u53D6\u5E76\u83B7\u53D6\u6B64\u6587\u6863\u7684\u5B8C\u6574\u526F\u672C",
      "\u3053\u306E\u6587\u66F8\u3092\u8AAD\u307F\u53D6\u308A\u3001\u5B8C\u5168\u306A\u30B3\u30D4\u30FC\u3092\u53D6\u5F97\u3059\u308B",
      "\uC774 \uBB38\uC11C\uB97C \uC77D\uACE0 \uC804\uCCB4 \uC0AC\uBCF8 \uAC00\uC838\uC624\uAE30"
    ]
  ],
  [
    "Change the selection in this document",
    [
      "Modifier la s\xE9lection dans ce document",
      "Die Auswahl in diesem Dokument \xE4ndern",
      "Modificar la selecci\xF3n de este documento",
      "\u66F4\u6539\u6B64\u6587\u6863\u4E2D\u9009\u4E2D\u7684\u5185\u5BB9",
      "\u3053\u306E\u6587\u66F8\u3067\u9078\u629E\u3055\u308C\u3066\u3044\u308B\u5185\u5BB9\u3092\u66F8\u304D\u63DB\u3048\u308B",
      "\uC774 \uBB38\uC11C\uC5D0\uC11C \uC120\uD0DD\uD55C \uB0B4\uC6A9 \uBCC0\uACBD"
    ]
  ],
  [
    "Read and change this document",
    [
      "Lire et modifier ce document",
      "Dieses Dokument lesen und \xE4ndern",
      "Leer y modificar este documento",
      "\u8BFB\u53D6\u5E76\u66F4\u6539\u6B64\u6587\u6863",
      "\u3053\u306E\u6587\u66F8\u3092\u8AAD\u307F\u53D6\u308A\u3001\u5909\u66F4\u3059\u308B",
      "\uC774 \uBB38\uC11C \uC77D\uAE30 \uBC0F \uBCC0\uACBD"
    ]
  ],
  [
    "Request an unsupported permission ({permission})",
    [
      "Demander une autorisation non prise en charge ({permission})",
      "Eine nicht unterst\xFCtzte Berechtigung anfordern ({permission})",
      "Solicitar un permiso no compatible ({permission})",
      "\u8BF7\u6C42\u4E0D\u53D7\u652F\u6301\u7684\u6743\u9650\uFF08{permission}\uFF09",
      "\u672A\u5BFE\u5FDC\u306E\u30A2\u30AF\u30BB\u30B9\u8A31\u53EF\uFF08{permission}\uFF09\u3092\u8981\u6C42\u3059\u308B",
      "\uC9C0\uC6D0\uB418\uC9C0 \uC54A\uB294 \uAD8C\uD55C \uC694\uCCAD({permission})"
    ]
  ],
  [
    "Update this add-in and keep version {version}",
    [
      "Mettre \xE0 jour ce compl\xE9ment en conservant la version {version}",
      "Dieses Add-In aktualisieren und Version {version} beibehalten",
      "Actualizar este complemento y mantener la versi\xF3n {version}",
      "\u66F4\u65B0\u6B64\u52A0\u8F7D\u9879\u5E76\u4FDD\u7559\u7248\u672C {version}",
      "\u30D0\u30FC\u30B8\u30E7\u30F3 {version} \u306E\u307E\u307E\u3053\u306E\u30A2\u30C9\u30A4\u30F3\u3092\u66F4\u65B0",
      "\uBC84\uC804 {version}\uC744 \uC720\uC9C0\uD558\uBA74\uC11C \uC774 \uCD94\uAC00 \uAE30\uB2A5 \uC5C5\uB370\uC774\uD2B8"
    ]
  ],
  [
    "Update from {oldVersion} to {newVersion}",
    [
      "Mettre \xE0 jour de la version {oldVersion} vers la version {newVersion}",
      "Von Version {oldVersion} auf Version {newVersion} aktualisieren",
      "Actualizar de la versi\xF3n {oldVersion} a la versi\xF3n {newVersion}",
      "\u4ECE {oldVersion} \u66F4\u65B0\u5230 {newVersion}",
      "{oldVersion} \u304B\u3089 {newVersion} \u306B\u66F4\u65B0",
      "{oldVersion}\uC5D0\uC11C {newVersion}(\uC73C)\uB85C \uC5C5\uB370\uC774\uD2B8"
    ]
  ],
  ["None", ["Aucun", "Keine", "Ninguno", "\u65E0", "\u306A\u3057", "\uC5C6\uC74C"]],
  ["Update", ["Mettre \xE0 jour", "Aktualisieren", "Actualizar", "\u66F4\u65B0", "\u66F4\u65B0", "\uC5C5\uB370\uC774\uD2B8"]],
  [
    "This add-in is already installed.",
    [
      "Ce compl\xE9ment est d\xE9j\xE0 install\xE9.",
      "Dieses Add-In ist bereits installiert.",
      "Este complemento ya est\xE1 instalado.",
      "\u6B64\u52A0\u8F7D\u9879\u5DF2\u5B89\u88C5\u3002",
      "\u3053\u306E\u30A2\u30C9\u30A4\u30F3\u306F\u65E2\u306B\u30A4\u30F3\u30B9\u30C8\u30FC\u30EB\u3055\u308C\u3066\u3044\u307E\u3059\u3002",
      "\uC774 \uCD94\uAC00 \uAE30\uB2A5\uC740 \uC774\uBBF8 \uC124\uCE58\uB418\uC5C8\uC2B5\uB2C8\uB2E4."
    ]
  ],
  [
    "Unsupported feature",
    [
      "Fonctionnalit\xE9 non prise en charge",
      "Nicht unterst\xFCtzte Funktion",
      "Caracter\xEDstica no compatible",
      "\u4E0D\u53D7\u652F\u6301\u7684\u529F\u80FD",
      "\u672A\u5BFE\u5FDC\u306E\u6A5F\u80FD",
      "\uC9C0\uC6D0\uB418\uC9C0 \uC54A\uB294 \uAE30\uB2A5"
    ]
  ],
  [
    "Unavailable requirement",
    [
      "Configuration requise non satisfaite",
      "Nicht erf\xFCllte Anforderung",
      "Requisito no satisfecho",
      "\u4E0D\u6EE1\u8DB3\u7684\u8981\u6C42",
      "\u6E80\u305F\u3055\u308C\u3066\u3044\u306A\u3044\u8981\u4EF6",
      "\uCDA9\uC871\uB418\uC9C0 \uC54A\uC740 \uC694\uAD6C \uC0AC\uD56D"
    ]
  ],
  [
    "The add-in manifest is invalid.",
    [
      "Le manifeste du compl\xE9ment est invalide.",
      "Das Add-In-Manifest ist ung\xFCltig.",
      "El manifiesto del complemento no es v\xE1lido.",
      "\u52A0\u8F7D\u9879\u6E05\u5355\u65E0\u6548\u3002",
      "\u30A2\u30C9\u30A4\u30F3 \u30DE\u30CB\u30D5\u30A7\u30B9\u30C8\u304C\u7121\u52B9\u3067\u3059\u3002",
      "\uCD94\uAC00 \uAE30\uB2A5 \uB9E4\uB2C8\uD398\uC2A4\uD2B8\uAC00 \uC798\uBABB\uB418\uC5C8\uC2B5\uB2C8\uB2E4."
    ]
  ],
  [
    "The add-in package is invalid or missing a file.",
    [
      "Le package du compl\xE9ment est invalide ou il manque un fichier.",
      "Das Add-In-Paket ist ung\xFCltig oder eine Datei fehlt.",
      "El paquete del complemento no es v\xE1lido o le falta un archivo.",
      "\u52A0\u8F7D\u9879\u5305\u65E0\u6548\u6216\u7F3A\u5C11\u6587\u4EF6\u3002",
      "\u30A2\u30C9\u30A4\u30F3 \u30D1\u30C3\u30B1\u30FC\u30B8\u304C\u7121\u52B9\u304B\u3001\u30D5\u30A1\u30A4\u30EB\u304C\u4E0D\u8DB3\u3057\u3066\u3044\u307E\u3059\u3002",
      "\uCD94\uAC00 \uAE30\uB2A5 \uD328\uD0A4\uC9C0\uAC00 \uC798\uBABB\uB418\uC5C8\uAC70\uB098 \uD30C\uC77C\uC774 \uB204\uB77D\uB418\uC5C8\uC2B5\uB2C8\uB2E4."
    ]
  ],
  [
    "The add-in file exceeds the size or entry limit.",
    [
      "Le fichier du compl\xE9ment d\xE9passe la limite de taille ou de nombre d\u2019entr\xE9es.",
      "Die Add-In-Datei \xFCberschreitet die Grenze f\xFCr Gr\xF6\xDFe oder Anzahl der Eintr\xE4ge.",
      "El archivo supera el l\xEDmite de tama\xF1o o de entradas.",
      "\u52A0\u8F7D\u9879\u6587\u4EF6\u8D85\u8FC7\u5927\u5C0F\u6216\u6761\u76EE\u6570\u9650\u5236\u3002",
      "\u30A2\u30C9\u30A4\u30F3 \u30D5\u30A1\u30A4\u30EB\u304C\u30B5\u30A4\u30BA\u307E\u305F\u306F\u9805\u76EE\u6570\u306E\u4E0A\u9650\u3092\u8D85\u3048\u3066\u3044\u307E\u3059\u3002",
      "\uCD94\uAC00 \uAE30\uB2A5 \uD30C\uC77C\uC774 \uD06C\uAE30 \uB610\uB294 \uD56D\uBAA9 \uC218 \uC81C\uD55C\uC744 \uCD08\uACFC\uD569\uB2C8\uB2E4."
    ]
  ],
  [
    "The add-in specifies an unsafe URL or origin.",
    [
      "Le compl\xE9ment indique une URL ou une origine non s\xFBre.",
      "Das Add-In gibt eine unsichere URL oder einen unsicheren Ursprung an.",
      "El complemento especifica una URL o un origen no seguros.",
      "\u52A0\u8F7D\u9879\u6307\u5B9A\u4E86\u4E0D\u5B89\u5168\u7684 URL \u6216\u6765\u6E90\u3002",
      "\u30A2\u30C9\u30A4\u30F3\u306B\u5B89\u5168\u3067\u306A\u3044 URL \u307E\u305F\u306F\u30AA\u30EA\u30B8\u30F3\u304C\u6307\u5B9A\u3055\u308C\u3066\u3044\u307E\u3059\u3002",
      "\uCD94\uAC00 \uAE30\uB2A5\uC5D0 \uC548\uC804\uD558\uC9C0 \uC54A\uC740 URL \uB610\uB294 \uC6D0\uBCF8\uC774 \uC9C0\uC815\uB418\uC5C8\uC2B5\uB2C8\uB2E4."
    ]
  ],
  [
    "The add-in does not support this editor.",
    [
      "Le compl\xE9ment ne prend pas en charge cet \xE9diteur.",
      "Das Add-In unterst\xFCtzt diesen Editor nicht.",
      "El complemento no es compatible con este editor.",
      "\u6B64\u52A0\u8F7D\u9879\u4E0D\u652F\u6301\u6B64\u7F16\u8F91\u5668\u3002",
      "\u3053\u306E\u30A2\u30C9\u30A4\u30F3\u306F\u3053\u306E\u30A8\u30C7\u30A3\u30BF\u30FC\u306B\u5BFE\u5FDC\u3057\u3066\u3044\u307E\u305B\u3093\u3002",
      "\uC774 \uCD94\uAC00 \uAE30\uB2A5\uC740 \uC774 \uD3B8\uC9D1\uAE30\uB97C \uC9C0\uC6D0\uD558\uC9C0 \uC54A\uC2B5\uB2C8\uB2E4."
    ]
  ],
  [
    "This manifest version is unsupported.",
    [
      "Cette version du manifeste n\u2019est pas prise en charge.",
      "Diese Manifestversion wird nicht unterst\xFCtzt.",
      "Esta versi\xF3n del manifiesto no es compatible.",
      "\u4E0D\u652F\u6301\u6B64\u6E05\u5355\u7248\u672C\u3002",
      "\u3053\u306E\u30DE\u30CB\u30D5\u30A7\u30B9\u30C8 \u30D0\u30FC\u30B8\u30E7\u30F3\u306B\u306F\u5BFE\u5FDC\u3057\u3066\u3044\u307E\u305B\u3093\u3002",
      "\uC774 \uB9E4\uB2C8\uD398\uC2A4\uD2B8 \uBC84\uC804\uC740 \uC9C0\uC6D0\uB418\uC9C0 \uC54A\uC2B5\uB2C8\uB2E4."
    ]
  ],
  [
    "This add-in type is unsupported.",
    [
      "Ce type de compl\xE9ment n\u2019est pas pris en charge.",
      "Dieser Add-In-Typ wird nicht unterst\xFCtzt.",
      "Este tipo de complemento no es compatible.",
      "\u4E0D\u652F\u6301\u6B64\u52A0\u8F7D\u9879\u7C7B\u578B\u3002",
      "\u3053\u306E\u7A2E\u985E\u306E\u30A2\u30C9\u30A4\u30F3\u306B\u306F\u5BFE\u5FDC\u3057\u3066\u3044\u307E\u305B\u3093\u3002",
      "\uC774 \uCD94\uAC00 \uAE30\uB2A5 \uC720\uD615\uC740 \uC9C0\uC6D0\uB418\uC9C0 \uC54A\uC2B5\uB2C8\uB2E4."
    ]
  ]
]);
function addInLocale(locale) {
  return i18n.normalizeLocale(locale, locales, "en");
}
function localAddInText(locale, fallback) {
  const index = locales.findIndex((candidate) => candidate === locale);
  return (label) => messages.get(label)?.[index] ?? fallback(label);
}
var permissionLabels = /* @__PURE__ */ new Map([
  ["Document.Restricted.User", "Use add-in settings and check the active document view"],
  ["Document.Read.User", "Read this document"],
  ["Document.ReadAll.User", "Read and obtain a full copy of this document"],
  ["Document.Write.User", "Change the selection in this document"],
  ["Document.ReadWrite.User", "Read and change this document"]
]);
function permissionText(permission, t) {
  const label = permissionLabels.get(permission);
  return label ? t(label) : t("Request an unsupported permission ({permission})").replace("{permission}", permission);
}

// src/ribbon/add-in-local-dialog.ts
var featureLabels = /* @__PURE__ */ new Map([
  ["executefunction", "Function commands"],
  ["built-in ribbon tab", "Built-in ribbon tab placement"],
  ["automatic task pane", "Automatic task panes"],
  ["web application identity", "Microsoft sign-in"],
  ["contextmenu", "Context menus"],
  ["togglebutton", "Toggle commands"],
  ["shared runtime", "Shared runtimes"],
  ["mobile form factor", "Mobile add-ins"],
  ["dynamic ribbon command", "Dynamic ribbon commands"],
  ["versionoverrides", "Manifest version overrides"]
]);
function addInIssueLabel(issue, t) {
  if (issue.kind === "requirement")
    return `${t("Unavailable requirement")} \xB7 ${issue.requirement.name} ${issue.requirement.minVersion}`;
  const feature = featureLabels.get(issue.feature.toLowerCase());
  return feature ? `${t("Unsupported feature")} \xB7 ${t(feature)}` : t("Unsupported feature");
}
function addInIssueLabels(manifest, t) {
  return [...new Set(manifest.issues.map((issue) => addInIssueLabel(issue, t)))].slice(0, 12);
}
function addInConsent(preview, previous, t) {
  const { manifest } = preview;
  const characters = Array.from(manifest.description);
  const oldVersion = previous?.manifest.version;
  const newVersion = manifest.version;
  return {
    description: characters.length > 250 ? `${characters.slice(0, 249).join("")}\u2026` : manifest.description,
    permissions: manifest.permissions.length ? manifest.permissions.map((permission) => permissionText(permission, t)) : [t("None")],
    origins: [.../* @__PURE__ */ new Set([...manifest.entryOrigins, ...manifest.declaredOrigins])].join(", "),
    update: oldVersion && previous?.digest !== preview.digest ? oldVersion === newVersion ? t("Update this add-in and keep version {version}").replace("{version}", newVersion) : t("Update from {oldVersion} to {newVersion}").replace("{oldVersion}", oldVersion).replace("{newVersion}", newVersion) : void 0
  };
}

// src/ribbon/add-in-manifest-tabs.ts
var MANIFEST_TAB_PREFIX = "installed-add-in.";
function addInManifestTabs(host, installed, launcher, t, syncTabs) {
  const tabs = [...installed.values()].flatMap(
    (addIn) => addIn.manifest.tabs.filter(
      ({ groups }) => !groups.every(
        ({ commands }) => commands.every(
          (command) => command.kind === "inactive" && command.issue.kind === "unsupported" && command.issue.feature === "built-in ribbon tab"
        )
      )
    ).map((tab) => ({
      id: `${MANIFEST_TAB_PREFIX}${addIn.manifest.id}.${tab.id}`,
      label: tab.label,
      groups: tab.groups.map((group) => ({
        label: group.label,
        commands: group.commands.map((command, index) => {
          const id = `${group.id}.${index}`;
          const iconImage = addInIcon(addIn.manifest);
          const common = {
            id,
            label: command.label,
            icon: "addIns",
            ...iconImage && { iconImage }
          };
          if (command.kind === "inactive") {
            const { issue } = command;
            return {
              ...common,
              disabled: true,
              title: addInIssueLabel(issue, t)
            };
          }
          const { reason } = launcher.pane(addIn, command.url);
          return reason ? { ...common, disabled: true, title: reason } : {
            ...common,
            run: () => void launcher.open(addIn, command.url)
          };
        })
      }))
    }))
  );
  const ribbon = host.querySelector("office-ui-ribbon, pptx-ui-ribbon-tabs");
  if (!ribbon) return;
  if ("setInstalledAddInTabs" in ribbon && typeof ribbon.setInstalledAddInTabs === "function")
    return ribbon.setInstalledAddInTabs(tabs);
  syncTabs?.(ribbon, tabs);
}

// src/ribbon/add-in-installed-tabs.ts
function editorAddIns(scope) {
  const ribbons = scope.querySelectorAll("office-ui-ribbon, pptx-ui-ribbon-tabs");
  return [...ribbons].flatMap((ribbon) => {
    const tabs = () => [
      ...ribbon.shadowRoot?.querySelectorAll('button[role="tab"]') ?? []
    ];
    const installed = /* @__PURE__ */ new Map();
    for (const panel of ribbon.querySelectorAll(":scope > [data-add-in]")) {
      const { ribbonTab, label } = panel.dataset;
      if (ribbonTab && label && !ribbonTab.startsWith(MANIFEST_TAB_PREFIX))
        installed.set(ribbonTab, label);
    }
    for (const tab of tabs()) {
      const id = tab.dataset.ribbonAddInTab;
      const label = tab.textContent?.trim();
      if (id && label && !id.startsWith(MANIFEST_TAB_PREFIX)) installed.set(id, label);
    }
    return [...installed].map(([id, label]) => ({
      id,
      label,
      open: () => {
        const tab = tabs().find((button) => button.dataset.tab === id);
        if (tab?.isConnected) {
          tab.click();
          tab.focus({ preventScroll: true });
        }
      }
    }));
  });
}

// src/ribbon/add-in-launch.ts
function addInLauncher(options, installed, t) {
  const { host, product, scopes, selection } = options;
  const store = chunk2IHRYW64_cjs.addInPreferences(scopes);
  function pane(addIn, source = addIn.manifest.pane) {
    const runtime = chunkAKYE7XND_cjs.addInRuntime(scopes);
    if (addIn.manifest.identity)
      return { reason: t("Microsoft sign-in and access tokens are unavailable.") };
    if (!runtime)
      return { reason: t("Installed for this editor. Running add-ins is unavailable.") };
    if (runtime.frameSrcEnforced !== true)
      return { reason: t("The host must enforce a frame policy to run add-ins.") };
    if (!source) {
      const hasPaneCommand = addIn.manifest.tabs.some(
        ({ groups }) => groups.some(({ commands }) => commands.some(({ kind }) => kind === "taskPane"))
      );
      return {
        reason: t(
          hasPaneCommand ? "Open the task pane from its ribbon command." : "This add-in has no compatible task pane."
        )
      };
    }
    const url = chunkAKYE7XND_cjs.allowedPaneUrl(source, runtime);
    if (!url || url.origin === host.ownerDocument.location?.origin)
      return { reason: t("The host has not approved this task pane origin.") };
    return { url, runtime };
  }
  async function open(addIn, source, restoreFocus) {
    if (product === "visio") return;
    const { manifest } = addIn;
    const opener = chunkXENKDXY6_cjs.deepActiveElement(host.ownerDocument);
    const currentPane = () => {
      const current = installed.get(manifest.id);
      if (!host.isConnected || current?.digest !== addIn.digest || chunk2IHRYW64_cjs.addInPreferences(scopes) !== store)
        return;
      if (source !== void 0 && !current.manifest.tabs.some(
        ({ groups }) => groups.some(
          ({ commands }) => commands.some((command) => command.kind === "taskPane" && command.url === source)
        )
      ))
        return;
      return pane(current, source);
    };
    const live = currentPane();
    if (!live?.url) return;
    const { openAddInPane } = await import('./add-in-pane-GJVS7FM6.cjs');
    const active = () => {
      const current = currentPane();
      return current?.url?.href === live.url.href && current.runtime === live.runtime;
    };
    if (!active()) return;
    const access = await (live.runtime.selection ?? selection)?.();
    if (!active()) return;
    openAddInPane(host, {
      id: manifest.id,
      url: live.url,
      name: manifest.name,
      product,
      permissions: manifest.permissions,
      selection: access,
      active,
      scopes,
      t,
      restoreFocus: restoreFocus ?? (() => {
        if (opener instanceof HTMLElement && opener.isConnected) opener.focus();
      })
    });
  }
  const close = (id) => {
    const pane2 = host.querySelector("office-ui-add-in-pane");
    if (pane2?.dataset.addInId === id) pane2.remove();
  };
  return { pane, open, close };
}

// src/ribbon/add-in-requirements.ts
var selectionSets = /* @__PURE__ */ new Map([
  ["selection", "1.1"],
  ["textcoercion", "1.1"]
]);
function isSelectionSet(name) {
  return selectionSets.has(name.toLowerCase());
}
function addInCapabilities(hasSelection) {
  return hasSelection ? { sets: selectionSets } : {};
}

// src/ribbon/add-in-settings.ts
var CATALOG = /* @__PURE__ */ Symbol.for("office-ui.add-in-catalog");
var STOREFRONT = /* @__PURE__ */ Symbol.for("office-ui.add-in-storefront");
var RESOLVER = /* @__PURE__ */ Symbol.for("office-ui.add-in-marketplace-resolver");
function addInSettings(scopes) {
  let catalog;
  let storefront;
  let resolver;
  for (const current of scopes) {
    const settings = current;
    catalog ??= settings[CATALOG];
    storefront ??= settings[STOREFRONT];
    if (resolver === void 0) resolver = settings[RESOLVER];
  }
  return { catalog: catalog ?? [], storefront: storefront ?? "off", resolver };
}

// src/dialog/add-ins-session.ts
var sourceBytes = /* @__PURE__ */ new WeakMap();
var validatedWithSelection = /* @__PURE__ */ new WeakMap();
function addInSession(options, restoreFocus = () => {
}) {
  const { host, manifestLocale, product, scopes } = options;
  const locale = addInLocale(manifestLocale);
  const installed = chunk2IHRYW64_cjs.localAddIns(host);
  const t = localAddInText(locale, options.t);
  const launcher = addInLauncher(options, installed, t);
  const store = chunk2IHRYW64_cjs.addInPreferences(scopes);
  const hasSelection = () => product === "word" || product === "excel" || Boolean(chunkAKYE7XND_cjs.addInRuntime(scopes)?.selection ?? options.selection);
  const manifestOptions = (selection = hasSelection()) => ({
    locale: manifestLocale,
    capabilities: addInCapabilities(selection)
  });
  const syncTabs = () => addInManifestTabs(host, installed, launcher, t, options.syncTabs);
  const restore = store && product !== "visio" ? async (signal, saved) => {
    const files = saved ?? await store.read(product);
    if (signal.aborted) return;
    const restored = /* @__PURE__ */ new Map();
    if (files.length) {
      const { readLocalAddIn } = await import('./add-in-manifest-file-OTI6K7V2.cjs');
      const selection = hasSelection();
      for (const file of files.slice(0, chunk2IHRYW64_cjs.INSTALLED_ADD_IN_LIMIT)) {
        if (signal.aborted) return;
        try {
          const bytes = new Uint8Array(file);
          const addIn = await readLocalAddIn(bytes, {
            ...manifestOptions(selection),
            host: product
          });
          const prior = installed.get(addIn.manifest.id);
          const entry = prior?.digest === addIn.digest && prior.manifest.name === addIn.manifest.name && validatedWithSelection.get(prior) === selection ? prior : addIn;
          sourceBytes.set(entry, bytes);
          validatedWithSelection.set(entry, selection);
          restored.set(addIn.manifest.id, entry);
        } catch {
        }
      }
    }
    if (signal.aborted) return;
    for (const [id, addIn] of installed) if (restored.get(id) !== addIn) launcher.close(id);
    installed.clear();
    for (const [id, addIn] of restored) installed.set(id, addIn);
  } : void 0;
  return {
    ...addInSettings(scopes),
    host,
    installed,
    launcher,
    syncTabs,
    restore,
    tabs: editorAddIns(host),
    t,
    product,
    locale,
    manifestOptions,
    async refreshRuntime(signal) {
      if (product === "powerpoint") {
        const selection = hasSelection();
        for (const [id, entry] of installed) {
          const bytes = sourceBytes.get(entry);
          if (!bytes || validatedWithSelection.get(entry) === selection) continue;
          if (!entry.manifest.requirements.some(
            ({ kind, name }) => kind === "set" && isSelectionSet(name)
          ))
            continue;
          const { readLocalAddIn } = await import('./add-in-manifest-file-OTI6K7V2.cjs');
          const refreshed = await readLocalAddIn(bytes, {
            ...manifestOptions(selection),
            host: product
          });
          if (signal.aborted) return;
          if (installed.get(id) !== entry || refreshed.digest !== entry.digest) continue;
          sourceBytes.set(refreshed, bytes);
          validatedWithSelection.set(refreshed, selection);
          installed.set(id, refreshed);
        }
      }
      if (!signal.aborted) await syncTabs();
    },
    restoreFocus,
    async install({ addIn, bytes, previous }) {
      const id = addIn.manifest.id;
      if (installed.get(id) !== previous || !previous && installed.size >= chunk2IHRYW64_cjs.INSTALLED_ADD_IN_LIMIT)
        throw new Error("Add-in installation changed or reached its limit.");
      const owned = new Uint8Array(bytes);
      if (store && product !== "visio") await store.write(product, id, bytes);
      if (chunk2IHRYW64_cjs.addInPreferences(scopes) !== store) return;
      launcher.close(id);
      sourceBytes.set(addIn, owned);
      validatedWithSelection.set(addIn, hasSelection());
      installed.set(id, addIn);
      await syncTabs();
    },
    async remove(id) {
      if (store && product !== "visio") await store.write(product, id, void 0);
      if (chunk2IHRYW64_cjs.addInPreferences(scopes) !== store) return;
      launcher.close(id);
      installed.delete(id);
      syncTabs();
    }
  };
}
async function restoreMountedAddIns(options, signal, files, clearTabs) {
  if (signal.aborted || !options.host.isConnected) return;
  const session = addInSession(options);
  if (clearTabs) await session.syncTabs();
  await session.restore?.(signal, files);
  if (!signal.aborted && options.host.isConnected) await session.syncTabs();
}
async function refreshMountedAddIns(options, signal) {
  if (signal.aborted || !options.host.isConnected) return;
  await addInSession(options).refreshRuntime(signal);
  if (!signal.aborted) options.host.dispatchEvent(new Event(chunkAKYE7XND_cjs.ADD_IN_RUNTIME_REFRESHED));
}

exports.MANIFEST_TAB_PREFIX = MANIFEST_TAB_PREFIX;
exports.addInConsent = addInConsent;
exports.addInIcon = addInIcon;
exports.addInIssueLabels = addInIssueLabels;
exports.addInSession = addInSession;
exports.refreshMountedAddIns = refreshMountedAddIns;
exports.restoreMountedAddIns = restoreMountedAddIns;
