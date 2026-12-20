import { OfficeElement, controlStyles, flag, emit, definer } from './chunk-RC3W3CDI.js';
import { html, nothing } from 'lit';
import { live } from 'lit/directives/live.js';
import { chartExFamilyOf, chartExSpaceDataSheet, CHART_EX_FAMILIES, CHART_EX_MAP_PROJECTIONS } from 'ooxml-core/chart';
import { normalizeLocale } from 'ooxml-core/i18n';

var UNITS = [
  ["", "Automatic"],
  ["hundreds", "Hundreds"],
  ["thousands", "Thousands"],
  ["millions", "Millions"],
  ["billions", "Billions"]
];
function select(host, key, value, options, change) {
  return html`<label
		>${host.t(key)}<select
			aria-label=${host.t(key)}
			.value=${live(value)}
			?disabled=${host.disabled}
			@change=${(e) => change(e.target.value)}
			>${options.map(([id, label]) => html`<option value=${id}>${host.t(label)}</option>`)}</select
		></label
	>`;
}
function text(host, key, value, change) {
  return html`<label
		>${host.t(key)}<input
			type="text"
			aria-label=${host.t(key)}
			.value=${live(value)}
			?disabled=${host.disabled}
			@change=${(e) => change(e.target.value)}
	/></label>`;
}
function chartExAxisOptions(host, space, axisIndex) {
  let axis = space.plotArea.axes[axisIndex];
  if (!axis) return nothing;
  let edit = (value2) => host.send({ op: "axisOptions", axisIndex, edit: value2 }), value = axis.scaling?.kind === "val";
  return html`${host.check("Visible", !axis.hidden, (visible) => edit({ visible }))}${text(
    host,
    "Axis title",
    axis.title?.tx?.value ?? axis.title?.tx?.rich?.text ?? "",
    (title) => edit({ title: title.trim() || null })
  )}${host.check(
    "Major gridlines",
    !!axis.majorGridlines,
    (majorGridlines) => edit({ majorGridlines })
  )}${host.check(
    "Minor gridlines",
    !!axis.minorGridlines,
    (minorGridlines) => edit({ minorGridlines })
  )}${value ? html`${text(
    host,
    "Number format",
    axis.numberFormat?.formatCode ?? "",
    (code) => edit({
      numberFormat: code.trim() ? { formatCode: code.trim(), sourceLinked: false } : null
    })
  )}${axis.units?.unit === "percentage" ? nothing : select(
    host,
    "Display units",
    axis.units?.unit ?? "",
    UNITS,
    (unit) => edit({ units: unit || null })
  )}` : nothing}`;
}
function chartExSeriesOptions(host, space, seriesIndex) {
  let series = space.plotArea.series[seriesIndex];
  if (!series || series.ownerIndex !== void 0) return nothing;
  let layout = series.layoutProperties, family = chartExFamilyOf(space), name = text(
    host,
    "Series name",
    series.tx?.value ?? series.tx?.rich?.text ?? "",
    (value) => host.send({ op: "seriesName", seriesIndex, name: value })
  ), bins = family === "clusteredColumn" || family === "pareto" ? html`${host.check(
    "By category",
    !!layout?.aggregation,
    (byCategory) => host.send({
      op: "binning",
      seriesIndex,
      binning: byCategory ? "category" : { ...layout?.binning }
    })
  )}${layout?.aggregation ? nothing : ["overflow", "underflow"].map(
    (key) => host.number(
      key === "overflow" ? "Overflow bin" : "Underflow bin",
      typeof layout?.binning?.[key] == "number" ? layout.binning[key] : void 0,
      (limit) => host.send({
        op: "binning",
        seriesIndex,
        binning: { ...layout?.binning, [key]: limit ?? "auto" }
      })
    )
  )}` : nothing, funnelAxis = space.plotArea.axes.findIndex((axis) => axis.scaling?.kind === "cat"), funnel = family === "funnel" && funnelAxis >= 0 ? host.number(
    "Gap width",
    (() => {
      let scaling = space.plotArea.axes[funnelAxis].scaling;
      return scaling?.kind === "cat" && typeof scaling.gapWidth == "number" ? Math.round(scaling.gapWidth * 100) : void 0;
    })(),
    (percent) => {
      percent !== void 0 && (percent < 0 || percent > 500) || host.send({
        op: "axis",
        axisIndex: funnelAxis,
        edit: {
          scaling: { kind: "cat", gapWidth: percent === void 0 ? "auto" : percent / 100 }
        }
      });
    }
  ) : nothing, geography = layout?.geography, map = family === "regionMap" ? html`<fieldset
					><legend>${host.t("Map")}</legend>${geography ? html`${select(
    host,
    "Map projection",
    geography.projectionType ?? "auto",
    [
      ["auto", "Automatic"],
      ...CHART_EX_MAP_PROJECTIONS.map(
        (id) => [id, id.charAt(0).toUpperCase() + id.slice(1)]
      )
    ],
    (projectionType) => host.send({
      op: "regionMap",
      seriesIndex,
      options: {
        projectionType
      }
    })
  )}${select(
    host,
    "Map area",
    geography.viewedRegionType ?? "auto",
    [
      ["auto", "Automatic"],
      ["dataOnly", "Only regions with data"],
      ["world", "World"]
    ],
    (viewedRegionType) => host.send({
      op: "regionMap",
      seriesIndex,
      options: { viewedRegionType }
    })
  )}` : nothing}${select(
    host,
    "Map labels",
    layout?.regionLabelLayout ?? "auto",
    [
      ["auto", "Automatic"],
      ["none", "None"],
      ["bestFitOnly", "Best fit only"],
      ["showAll", "Show all"]
    ],
    (regionLabelLayout) => host.send({
      op: "regionMap",
      seriesIndex,
      options: { regionLabelLayout }
    })
  )}${geography?.geoCacheXml ? nothing : html`<p role="note">
									${host.t(
    "Map outlines here are approximate. Office draws a new map only after it adds map data through its online service."
  )}
								</p>`}</fieldset
				>` : nothing;
  return html`${name}${bins}${funnel}${map}`;
}
var en = [
  "Chart title",
  "Chart type",
  "Series",
  "Add series",
  "Remove series",
  "Connector lines",
  "Subtotal points",
  "Bin size",
  "Bin count",
  "Parent labels",
  "None",
  "Banner",
  "Overlapping",
  "Mean line",
  "Mean marker",
  "Outliers",
  "Inner points",
  "Quartile method",
  "Inclusive",
  "Exclusive",
  "Axis",
  "Minimum",
  "Maximum",
  "Major unit",
  "Minor unit",
  "Show tick labels",
  "Point label",
  "Show value",
  "Waterfall",
  "Histogram",
  "Box and Whisker",
  "Treemap",
  "Sunburst",
  "Funnel",
  "Map",
  "Series name",
  "Pareto line",
  "Visible",
  "Axis title",
  "Major gridlines",
  "Minor gridlines",
  "Number format",
  "Display units",
  "Category axis",
  "Value axis",
  "Percentage axis",
  "Automatic",
  "Hundreds",
  "Thousands",
  "Millions",
  "Billions",
  "By category",
  "Overflow bin",
  "Underflow bin",
  "Gap width",
  "Map projection",
  "Map area",
  "Map labels",
  "Mercator",
  "Miller",
  "Robinson",
  "Albers",
  "Only regions with data",
  "World",
  "Best fit only",
  "Show all",
  "Pareto",
  "Map outlines here are approximate. Office draws a new map only after it adds map data through its online service."
], dictionaries = {
  en,
  de: [
    "Diagrammtitel",
    "Diagrammtyp",
    "Datenreihe",
    "Datenreihe hinzuf\xFCgen",
    "Datenreihe entfernen",
    "Verbindungslinien",
    "Zwischensummenpunkte",
    "Klassenbreite",
    "Klassenanzahl",
    "\xDCbergeordnete Beschriftungen",
    "Keine",
    "Banner",
    "\xDCberlappend",
    "Mittelwertlinie",
    "Mittelwertmarkierung",
    "Ausrei\xDFer",
    "Innere Punkte",
    "Quartilmethode",
    "Inklusiv",
    "Exklusiv",
    "Achse",
    "Minimum",
    "Maximum",
    "Haupteinheit",
    "Hilfseinheit",
    "Teilstrichbeschriftungen anzeigen",
    "Datenpunktbeschriftung",
    "Wert anzeigen",
    "Wasserfall",
    "Histogramm",
    "Kastengrafik",
    "Treemap",
    "Sunburst",
    "Trichter",
    "Karte",
    "Datenreihenname",
    "Pareto-Linie",
    "Sichtbar",
    "Achsentitel",
    "Hauptgitternetzlinien",
    "Hilfsgitternetzlinien",
    "Zahlenformat",
    "Anzeigeeinheiten",
    "Rubrikenachse",
    "Gr\xF6\xDFenachse",
    "Prozentachse",
    "Automatisch",
    "Hunderter",
    "Tausender",
    "Millionen",
    "Milliarden",
    "Nach Kategorie",
    "\xDCberlaufklasse",
    "Unterlaufklasse",
    "Abstandsbreite",
    "Kartenprojektion",
    "Kartenbereich",
    "Kartenbeschriftungen",
    "Mercator",
    "Miller",
    "Robinson",
    "Albers",
    "Nur Regionen mit Daten",
    "Welt",
    "Nur optimale Anpassung",
    "Alle anzeigen",
    "Pareto",
    "Die Kartenumrisse sind hier angen\xE4hert. Office zeichnet eine neue Karte erst, nachdem es \xFCber seinen Onlinedienst Kartendaten hinzugef\xFCgt hat."
  ],
  fr: [
    "Titre du graphique",
    "Type de graphique",
    "S\xE9rie",
    "Ajouter une s\xE9rie",
    "Supprimer la s\xE9rie",
    "Lignes de connexion",
    "Points de sous-total",
    "Largeur de classe",
    "Nombre de classes",
    "\xC9tiquettes parentes",
    "Aucune",
    "Banni\xE8re",
    "Superpos\xE9es",
    "Ligne de moyenne",
    "Marqueur de moyenne",
    "Valeurs aberrantes",
    "Points internes",
    "M\xE9thode des quartiles",
    "Inclusive",
    "Exclusive",
    "Axe",
    "Minimum",
    "Maximum",
    "Unit\xE9 principale",
    "Unit\xE9 secondaire",
    "Afficher les \xE9tiquettes de graduation",
    "\xC9tiquette de point",
    "Afficher la valeur",
    "Cascade",
    "Histogramme",
    "Bo\xEEte \xE0 moustaches",
    "Compartimentage",
    "Rayons de soleil",
    "Entonnoir",
    "Carte",
    "Nom de la s\xE9rie",
    "Courbe de Pareto",
    "Visible",
    "Titre de l\u2019axe",
    "Quadrillage principal",
    "Quadrillage secondaire",
    "Format de nombre",
    "Unit\xE9s d\u2019affichage",
    "Axe des abscisses",
    "Axe des ordonn\xE9es",
    "Axe des pourcentages",
    "Automatique",
    "Centaines",
    "Milliers",
    "Millions",
    "Milliards",
    "Par cat\xE9gorie",
    "Classe de d\xE9passement sup\xE9rieur",
    "Classe de d\xE9passement inf\xE9rieur",
    "Largeur de l\u2019intervalle",
    "Projection cartographique",
    "Zone cartographique",
    "\xC9tiquettes de carte",
    "Mercator",
    "Miller",
    "Robinson",
    "Albers",
    "Uniquement les r\xE9gions avec des donn\xE9es",
    "Monde",
    "Ajustement optimal uniquement",
    "Afficher tout",
    "Pareto",
    "Les contours de la carte sont approximatifs ici. Office ne dessine une nouvelle carte qu\u2019apr\xE8s y avoir ajout\xE9 des donn\xE9es cartographiques via son service en ligne."
  ],
  es: [
    "T\xEDtulo del gr\xE1fico",
    "Tipo de gr\xE1fico",
    "Serie",
    "Agregar serie",
    "Quitar serie",
    "L\xEDneas de conexi\xF3n",
    "Puntos de subtotal",
    "Ancho del intervalo",
    "N\xFAmero de intervalos",
    "Etiquetas principales",
    "Ninguna",
    "Banda",
    "Superpuestas",
    "L\xEDnea de media",
    "Marcador de media",
    "Valores at\xEDpicos",
    "Puntos internos",
    "M\xE9todo de cuartiles",
    "Inclusivo",
    "Exclusivo",
    "Eje",
    "M\xEDnimo",
    "M\xE1ximo",
    "Unidad principal",
    "Unidad secundaria",
    "Mostrar etiquetas de graduaci\xF3n",
    "Etiqueta de punto",
    "Mostrar valor",
    "Cascada",
    "Histograma",
    "Cajas y bigotes",
    "Rect\xE1ngulos",
    "Proyecci\xF3n solar",
    "Embudo",
    "Mapa",
    "Nombre de la serie",
    "L\xEDnea de Pareto",
    "Visible",
    "T\xEDtulo del eje",
    "L\xEDneas de divisi\xF3n principales",
    "L\xEDneas de divisi\xF3n secundarias",
    "Formato de n\xFAmero",
    "Unidades de visualizaci\xF3n",
    "Eje de categor\xEDas",
    "Eje de valores",
    "Eje de porcentaje",
    "Autom\xE1tico",
    "Centenas",
    "Miles",
    "Millones",
    "Miles de millones",
    "Por categor\xEDa",
    "Discretizaci\xF3n de desbordamiento",
    "Discretizaci\xF3n de subdesbordamiento",
    "Ancho del intervalo",
    "Proyecci\xF3n de mapa",
    "\xC1rea del mapa",
    "Etiquetas de mapa",
    "Mercator",
    "Miller",
    "Robinson",
    "Albers",
    "Solo regiones con datos",
    "Mundo",
    "Solo mejor ajuste",
    "Mostrar todo",
    "Pareto",
    "Aqu\xED los contornos del mapa son aproximados. Office dibuja un mapa nuevo solo despu\xE9s de a\xF1adirle datos de mapa mediante su servicio en l\xEDnea."
  ],
  "zh-CN": [
    "\u56FE\u8868\u6807\u9898",
    "\u56FE\u8868\u7C7B\u578B",
    "\u7CFB\u5217",
    "\u6DFB\u52A0\u7CFB\u5217",
    "\u5220\u9664\u7CFB\u5217",
    "\u8FDE\u63A5\u7EBF",
    "\u5C0F\u8BA1\u6570\u636E\u70B9",
    "\u7BB1\u5BBD\u5EA6",
    "\u7BB1\u6570\u91CF",
    "\u7236\u7EA7\u6807\u7B7E",
    "\u65E0",
    "\u6A2A\u5E45",
    "\u91CD\u53E0",
    "\u5E73\u5747\u503C\u7EBF",
    "\u5E73\u5747\u503C\u6807\u8BB0",
    "\u5F02\u5E38\u503C",
    "\u5185\u90E8\u6570\u636E\u70B9",
    "\u56DB\u5206\u4F4D\u6570\u65B9\u6CD5",
    "\u5305\u542B",
    "\u4E0D\u5305\u542B",
    "\u5750\u6807\u8F74",
    "\u6700\u5C0F\u503C",
    "\u6700\u5927\u503C",
    "\u4E3B\u8981\u5355\u4F4D",
    "\u6B21\u8981\u5355\u4F4D",
    "\u663E\u793A\u523B\u5EA6\u6807\u7B7E",
    "\u6570\u636E\u70B9\u6807\u7B7E",
    "\u663E\u793A\u6570\u503C",
    "\u7011\u5E03\u56FE",
    "\u76F4\u65B9\u56FE",
    "\u7BB1\u5F62\u56FE",
    "\u6811\u72B6\u56FE",
    "\u65ED\u65E5\u56FE",
    "\u6F0F\u6597\u56FE",
    "\u5730\u56FE",
    "\u7CFB\u5217\u540D\u79F0",
    "\u6392\u5217\u7EBF",
    "\u53EF\u89C1",
    "\u5750\u6807\u8F74\u6807\u9898",
    "\u4E3B\u8981\u7F51\u683C\u7EBF",
    "\u6B21\u8981\u7F51\u683C\u7EBF",
    "\u6570\u5B57\u683C\u5F0F",
    "\u663E\u793A\u5355\u4F4D",
    "\u5206\u7C7B\u8F74",
    "\u6570\u503C\u8F74",
    "\u767E\u5206\u6BD4\u8F74",
    "\u81EA\u52A8",
    "\u767E",
    "\u5343",
    "\u767E\u4E07",
    "\u5341\u4EBF",
    "\u6309\u7C7B\u522B",
    "\u6EA2\u51FA\u7BB1",
    "\u4E0B\u6EA2\u7BB1",
    "\u95F4\u9699\u5BBD\u5EA6",
    "\u5730\u56FE\u6295\u5F71",
    "\u5730\u56FE\u533A\u57DF",
    "\u5730\u56FE\u6807\u7B7E",
    "\u58A8\u5361\u6258",
    "\u7C73\u52D2",
    "\u7F57\u5BBE\u68EE",
    "\u963F\u5C14\u4F2F\u65AF",
    "\u4EC5\u9650\u5305\u542B\u6570\u636E\u7684\u533A\u57DF",
    "\u4E16\u754C",
    "\u4EC5\u6700\u4F73\u5339\u914D",
    "\u5168\u90E8\u663E\u793A",
    "\u6392\u5217\u56FE",
    "\u6B64\u5904\u7684\u5730\u56FE\u8F6E\u5ED3\u4E3A\u8FD1\u4F3C\u503C\u3002Office \u4EC5\u5728\u901A\u8FC7\u5176\u8054\u673A\u670D\u52A1\u6DFB\u52A0\u5730\u56FE\u6570\u636E\u540E\u624D\u4F1A\u7ED8\u5236\u65B0\u5730\u56FE\u3002"
  ]
};
function chartExOptionsText(locale, key) {
  let normalized = normalizeLocale(locale, ["en", "de", "fr", "es", "zh-CN"], "en");
  return dictionaries[normalized][en.indexOf(key)] ?? key;
}

// raw-css:src/chart/chartex-options.css?raw
var chartex_options_default = `:host {
	display: block;
	color: var(--office-foreground);
	font: inherit;
}
fieldset {
	margin: 8px 0;
	border: 1px solid var(--office-border);
	padding: 8px;
}
label {
	display: flex;
	align-items: center;
	justify-content: space-between;
	gap: 8px;
	margin: 6px 0;
}
input,
select {
	color: var(--office-foreground);
	background: var(--office-surface);
	border: 1px solid var(--office-border);
	max-width: 180px;
	padding: 4px;
}
button {
	margin: 4px;
	color: var(--office-foreground);
	background: var(--office-surface);
	border: 1px solid var(--office-border);
	padding: 4px 8px;
}
`;

// src/chart/chartex-options.ts
var OfficeUiChartExOptions = class extends OfficeElement {
  static styles = controlStyles(chartex_options_default);
  static properties = {
    space: { attribute: false },
    locale: { type: String },
    disabled: flag
  };
  seriesIndex = 0;
  axisIndex = 0;
  pointIndex = 0;
  send(action) {
    this.disabled || emit(this, "office-chart-ex-edit", { action });
  }
  t(key) {
    return chartExOptionsText(this.locale ?? "en", key);
  }
  check(key, value, change) {
    return html`<label
			>${this.t(key)}<input
				type="checkbox"
				aria-label=${this.t(key)}
				.checked=${live(value ?? false)}
				?disabled=${this.disabled}
				@change=${(e) => change(e.target.checked)}
		/></label>`;
  }
  number(key, value, change) {
    return html`<label
			>${this.t(key)}<input
				type="number"
				aria-label=${this.t(key)}
				.value=${live(value === void 0 ? "" : String(value))}
				?disabled=${this.disabled}
				@change=${(e) => {
      let input = e.target, n = input.value === "" ? void 0 : Number(input.value);
      (n === void 0 || Number.isFinite(n)) && change(n);
    }}
		/></label>`;
  }
  host() {
    return {
      t: (key) => this.t(key),
      send: (action) => this.send(action),
      disabled: this.disabled,
      check: (key, value, change) => this.check(key, value, change),
      number: (key, value, change) => this.number(key, value, change)
    };
  }
  render() {
    let space = this.space;
    if (!space) return nothing;
    let index = Math.min(this.seriesIndex, space.plotArea.series.length - 1), series = space.plotArea.series[index];
    if (!series) return nothing;
    let options = series.layoutProperties, axisIndex = Math.min(this.axisIndex, Math.max(0, space.plotArea.axes.length - 1)), numeric = space.plotArea.axes[axisIndex], family = chartExFamilyOf(space) ?? "waterfall", layoutNames = {
      waterfall: "Waterfall",
      clusteredColumn: "Histogram",
      pareto: "Pareto",
      boxWhisker: "Box and Whisker",
      treemap: "Treemap",
      sunburst: "Sunburst",
      funnel: "Funnel",
      regionMap: "Map"
    }, value = (key) => numeric?.scaling?.kind === "val" && typeof numeric.scaling[key] == "number" ? numeric.scaling[key] : void 0, scale = (key, number) => this.send({
      op: "axis",
      axisIndex,
      edit: {
        scaling: {
          ...numeric?.scaling?.kind === "val" ? numeric.scaling : { kind: "val" },
          [key]: number ?? "auto"
        }
      }
    }), points = chartExSpaceDataSheet(space).categories.length, label = series.dataLabels?.labels.find((label2) => label2.index === this.pointIndex);
    return html` <label
				>${this.t("Chart title")}<input
					type="text"
					aria-label=${this.t("Chart title")}
					.value=${live(space.title?.tx?.value ?? space.title?.tx?.rich?.text ?? "")}
					?disabled=${this.disabled}
					@change=${(e) => this.send({ op: "title", text: e.target.value || void 0 })}
			/></label>
			<label
				>${this.t("Chart type")}<select
					aria-label=${this.t("Chart type")}
					.value=${live(family)}
					?disabled=${this.disabled}
					@change=${(e) => this.send({ op: "layout", layout: e.target.value })}
					>${CHART_EX_FAMILIES.filter((layout) => layout !== "regionMap" || family === "regionMap").map((layout) => html`<option value=${layout}>${this.t(layoutNames[layout])}</option>`)}</select
				></label
			>
			<label
				>${this.t("Series")}<select
					aria-label=${this.t("Series")}
					.value=${live(String(index))}
					@change=${(e) => {
      this.seriesIndex = Number(e.target.value), this.requestUpdate();
    }}
					>${space.plotArea.series.map((series2, i) => html`<option value=${i}>${series2.ownerIndex !== void 0 && series2.layoutId === "paretoLine" ? this.t("Pareto line") : series2.tx?.value ?? series2.tx?.rich?.text ?? i + 1}</option>`)}</select
				></label
			>
			<button
				?disabled=${this.disabled || family === "pareto" || !["boxWhisker", "clusteredColumn"].includes(series.layoutId)}
				@click=${() => this.send({ op: "addSeries", name: `${this.t("Series")} ${space.plotArea.series.length + 1}`, templateIndex: index })}
				>${this.t("Add series")}</button
			>
			<button
				?disabled=${this.disabled || space.plotArea.series.filter((s) => s.ownerIndex === void 0).length < 2}
				@click=${() => this.send({ op: "removeSeries", seriesIndex: index })}
				>${this.t("Remove series")}</button
			>
			${chartExSeriesOptions(this.host(), space, index)}
			${series.layoutId === "waterfall" ? html`<fieldset
							><legend>${this.t("Waterfall")}</legend>
							${this.check("Connector lines", options?.visibility?.connectorLines ?? true, (value2) => this.send({ op: "waterfall", seriesIndex: index, options: { connectorLines: value2 } }))}
							<label
								>${this.t("Subtotal points")}<input
									aria-label=${this.t("Subtotal points")}
									.value=${live((options?.subtotals ?? []).join(", "))}
									?disabled=${this.disabled}
									@change=${(e) => {
      let text2 = e.target.value, subtotals = text2.trim() ? text2.split(",").map((v) => Number(v.trim())) : [];
      subtotals.every((n) => Number.isSafeInteger(n) && n >= 0 && n < points) && this.send({ op: "waterfall", seriesIndex: index, options: { subtotals } });
    }} /></label
						></fieldset>` : nothing}
			${series.layoutId === "clusteredColumn" ? html`<fieldset
							><legend>${this.t("Histogram")}</legend>${this.number(
      "Bin size",
      options?.binning?.binSize,
      (value2) => {
        value2 !== void 0 && value2 > 0 && this.send({
          op: "binning",
          seriesIndex: index,
          binning: { ...options?.binning, binSize: value2 }
        });
      }
    )}${this.number("Bin count", options?.binning?.binCount, (value2) => {
      if (value2 !== void 0 && Number.isSafeInteger(value2) && value2 > 0) {
        let { binSize: _size, ...rest } = options?.binning ?? {};
        this.send({
          op: "binning",
          seriesIndex: index,
          binning: { ...rest, binCount: value2 }
        });
      }
    })}</fieldset
						>` : nothing}
			${series.layoutId === "treemap" ? html`<label
							>${this.t("Parent labels")}<select
								aria-label=${this.t("Parent labels")}
								.value=${live(options?.parentLabelLayout ?? "banner")}
								?disabled=${this.disabled}
								@change=${(e) => this.send({ op: "parentLabels", seriesIndex: index, layout: e.target.value })}
								>${["none", "banner", "overlapping"].map((v, i) => html`<option value=${v}>${this.t(["None", "Banner", "Overlapping"][i])}</option>`)}</select
							></label
						>` : nothing}
			${series.layoutId === "boxWhisker" ? html`<fieldset
							><legend>${this.t("Box and Whisker")}</legend
							>${["meanLine", "meanMarker", "outliers", "nonoutliers"].map((key, i) => this.check(["Mean line", "Mean marker", "Outliers", "Inner points"][i], options?.visibility?.[key], (value2) => this.send({ op: "boxWhisker", seriesIndex: index, options: { [key]: value2 } })))}<label
								>${this.t("Quartile method")}<select
									aria-label=${this.t("Quartile method")}
									.value=${live(options?.statistics?.quartileMethod ?? "inclusive")}
									?disabled=${this.disabled}
									@change=${(e) => this.send({ op: "boxWhisker", seriesIndex: index, options: { quartileMethod: e.target.value } })}
									><option value="inclusive">${this.t("Inclusive")}</option
									><option value="exclusive">${this.t("Exclusive")}</option></select
								></label
							></fieldset
						>` : nothing}
			${space.plotArea.axes.length ? html`<fieldset
							><legend>${this.t("Axis")}</legend
							><select
								aria-label=${this.t("Axis")}
								.value=${live(String(axisIndex))}
								@change=${(e) => {
      this.axisIndex = Number(e.target.value), this.requestUpdate();
    }}
								>${space.plotArea.axes.map((axis, i) => html`<option value=${i}>${this.t(axis.scaling?.kind === "cat" ? "Category axis" : axis.units?.unit === "percentage" ? "Percentage axis" : "Value axis")} ${axis.id ?? i + 1}</option>`)}</select
							>${numeric?.scaling?.kind === "val" ? html`${this.number("Minimum", value("min"), (n) => scale("min", n))}${this.number("Maximum", value("max"), (n) => scale("max", n))}${this.number(
      "Major unit",
      value("majorUnit"),
      (n) => {
        (n === void 0 || n > 0) && scale("majorUnit", n);
      }
    )}${this.number("Minor unit", value("minorUnit"), (n) => {
      (n === void 0 || n > 0) && scale("minorUnit", n);
    })}` : nothing}${this.check("Show tick labels", !!numeric?.tickLabels, (show) => this.send({ op: "tickLabels", axisIndex, visible: show }))}${chartExAxisOptions(this.host(), space, axisIndex)}</fieldset
						>` : nothing}
			<fieldset
				><legend>${this.t("Point label")}</legend
				><input
					type="number"
					min="0"
					max=${Math.max(0, points - 1)}
					aria-label=${this.t("Point label")}
					.value=${live(String(this.pointIndex))}
					@change=${(e) => {
      let n = Number(e.target.value);
      Number.isSafeInteger(n) && n >= 0 && n < points && (this.pointIndex = n, this.requestUpdate());
    }}
				/>${this.check("Show value", label?.visibility?.value ?? series.dataLabels?.visibility?.value, (show) => this.send({ op: "pointLabel", seriesIndex: index, pointIndex: this.pointIndex, label: { ...label, visibility: { ...label?.visibility, value: show } } }))}</fieldset
			>`;
  }
}, defineChartExOptions = definer(
  "office-ui-chart-ex-options",
  () => OfficeUiChartExOptions
);

export { defineChartExOptions };
