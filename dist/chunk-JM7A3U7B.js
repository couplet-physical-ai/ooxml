import { TeamsLitElement } from './chunk-HTV3INCR.js';
import { withTokens, definer } from './chunk-RC3W3CDI.js';
import { unsafeCSS, nothing, html } from 'lit';
import { styleMap } from 'lit/directives/style-map.js';

// raw-css:src/teams/app/presentation-preview.css?raw
var presentation_preview_default = ":host{scrollbar-gutter:stable;flex-direction:column;flex:1;min-height:0;display:flex;overflow:auto}nav{justify-content:center;align-items:center;gap:var(--office-space-3);padding:var(--office-space-2);flex-wrap:wrap;display:flex}button{font:inherit;color:inherit;padding:var(--office-space-2);border:var(--office-border-width) solid var(--office-teams-divider);border-radius:var(--office-radius-md);background:var(--office-background);cursor:pointer}button[aria-disabled=true]{cursor:default;opacity:.5}.hint,details{padding:var(--office-space-2) var(--office-space-3);margin:0}.hint{color:var(--office-teams-text-subtle)}.stage{min-width:0;min-height:12em;padding:var(--office-space-3);background:var(--office-background);flex:1;grid-template-columns:minmax(0,1fr);place-items:center;display:grid;overflow:hidden}.stage-frame{flex-shrink:0;position:relative}.stage-frame:focus-visible{outline:var(--office-border-width) solid var(--office-brand-primary);outline-offset:var(--office-space-1)}pre{white-space:pre-wrap;overflow-wrap:anywhere;font:inherit}";

// src/teams/app/presentation-preview.ts
async function loadPreviewRenderer() {
  let {
    buildEmbeddedFontStyles,
    buildFieldSubstitutionContext,
    createLazyChartRegistry,
    createTranslator,
    disposePptxRenderStage,
    glyphOutlineFontCache,
    loadPresentation,
    renderSlideStage,
    revokeBlobUrls
  } = await import('ooxml-ui/pptx/dom');
  return {
    buildEmbeddedFontStyles,
    buildFieldSubstitutionContext,
    createLazyChartRegistry,
    createTranslator,
    disposePptxRenderStage,
    glyphOutlineFontCache,
    loadPresentation,
    renderSlideStage,
    revokeBlobUrls
  };
}
var TeamsPresentationPreview = class extends TeamsLitElement {
  static styles = unsafeCSS(withTokens(presentation_preview_default));
  static properties = {
    data: { state: true },
    slide: { state: true },
    warnings: { state: true },
    availableWidth: { state: true },
    availableHeight: { state: true },
    fontCss: { state: true }
  };
  renderer;
  registry;
  stageNode = null;
  observer;
  resizeFrame = 0;
  fontUrls = [];
  /** Releases the shown deck's fonts from the shared glyph-outline cache. */
  releaseOutlineFonts;
  generation = 0;
  detachOutlineFonts;
  constructor() {
    super(), this.data = null, this.slide = 0, this.warnings = [], this.availableWidth = 0, this.availableHeight = 0, this.fontCss = "";
  }
  async load(bytes) {
    let generation = ++this.generation;
    this.clear();
    let renderer = await loadPreviewRenderer();
    if (generation !== this.generation || !this.isConnected) return;
    let data = await renderer.loadPresentation(new Uint8Array(bytes).buffer, {
      allowExternalImages: false,
      maxUncompressedBytes: 134217728
    });
    if (generation !== this.generation || !this.isConnected) {
      data.handler.dispose(), renderer.revokeBlobUrls(data.blobUrls);
      return;
    }
    try {
      let { width, height } = data.canvasSize;
      if (!data.slides.length) throw new Error(this.t("pptx.noSlides"));
      if (!(width > 0 && height > 0 && Number.isFinite(width) && Number.isFinite(height)))
        throw new Error(this.t("pptx.badSize"));
      this.renderer = renderer, this.registry = renderer.createLazyChartRegistry(), this.data = data, this.slide = 0, this.warnings = [
        ...new Set(
          [...data.warnings, ...data.slides.flatMap((slide) => slide.warnings ?? [])].map(
            (warning) => warning.message
          )
        )
      ];
      let fonts = renderer.buildEmbeddedFontStyles(
        data.embeddedFonts,
        (bytes2, mime) => URL.createObjectURL(new Blob([new Uint8Array(bytes2)], { type: mime }))
      );
      if (this.fontCss = fonts.fontFaceCss, this.fontUrls = fonts.objectUrls, this.releaseOutlineFonts = renderer.glyphOutlineFontCache.registerEmbeddedFonts(
        data.embeddedFonts
      ), this.detachOutlineFonts = renderer.glyphOutlineFontCache.subscribe(() => {
        this.showSlide(), this.requestUpdate();
      }), this.showSlide(), await this.updateComplete, generation !== this.generation || !this.isConnected) return;
      let stage = this.renderRoot.querySelector(".stage");
      stage && typeof ResizeObserver < "u" && (this.observer = new ResizeObserver((entries) => {
        let bounds = entries[0]?.contentRect;
        if (!bounds || !bounds.width || !bounds.height) return;
        let { width: width2, height: height2 } = bounds;
        Math.abs(width2 - this.availableWidth) < 0.5 && Math.abs(height2 - this.availableHeight) < 0.5 || (cancelAnimationFrame(this.resizeFrame), this.resizeFrame = requestAnimationFrame(() => {
          generation === this.generation && this.isConnected && (this.availableWidth = width2, this.availableHeight = height2);
        }));
      }), this.observer.observe(stage));
    } catch (error) {
      throw this.data === data ? this.clear() : (data.handler.dispose(), renderer.revokeBlobUrls(data.blobUrls)), error;
    }
  }
  stopMedia() {
    for (let media of this.stageNode?.querySelectorAll("video, audio") ?? []) {
      let player = media;
      player.pause(), player.removeAttribute("src"), player.load();
    }
    this.stageNode && this.renderer?.disposePptxRenderStage(this.stageNode), this.stageNode?.remove(), this.stageNode = null;
  }
  clear() {
    this.detachOutlineFonts?.(), this.detachOutlineFonts = void 0, cancelAnimationFrame(this.resizeFrame), this.observer?.disconnect(), this.observer = void 0, this.stopMedia(), this.data?.handler.dispose(), this.releaseOutlineFonts?.(), this.releaseOutlineFonts = void 0, this.renderer?.revokeBlobUrls([...this.data?.blobUrls ?? [], ...this.fontUrls]), this.fontUrls = [], this.fontCss = "", this.data = null, this.renderer = void 0, this.registry = void 0;
  }
  disconnectedCallback() {
    this.generation++, this.clear(), super.disconnectedCallback();
  }
  showSlide() {
    let { data, renderer, registry } = this, slide = data?.slides[this.slide];
    !data || !slide || !renderer || !registry || (this.stopMedia(), this.stageNode = renderer.renderSlideStage({
      document: this.ownerDocument,
      slide,
      canvasSize: data.canvasSize,
      mediaDataUrls: data.mediaDataUrls,
      registry,
      t: renderer.createTranslator(this.i18n.locale),
      ...data.colorScheme ? { colorScheme: data.colorScheme } : {},
      ...data.fontScheme ? { fontScheme: data.fontScheme } : {},
      ...data.formatScheme ? { formatScheme: data.formatScheme } : {},
      ...data.tableStyleMap ? { tableStyleMap: data.tableStyleMap } : {},
      fieldContext: renderer.buildFieldSubstitutionContext({
        headerFooter: data.headerFooter,
        customProperties: data.customProperties,
        slide,
        firstSlideNumber: data.firstSlideNumber
      }),
      reading: true
    }), this.stageNode.setAttribute("aria-label", this.t("pptx.slide", { n: this.slide + 1 })));
  }
  move(delta) {
    let next = Math.max(0, Math.min((this.data?.slides.length ?? 1) - 1, this.slide + delta));
    next !== this.slide && (this.slide = next, this.showSlide());
  }
  navigate(event) {
    event.composedPath()[0] === event.currentTarget && ["ArrowRight", "PageDown", "ArrowLeft", "PageUp"].includes(event.key) && (event.preventDefault(), this.move(["ArrowRight", "PageDown"].includes(event.key) ? 1 : -1));
  }
  render() {
    let data = this.data;
    if (!data) return nothing;
    let slide = data.slides[this.slide], atFirst = this.slide === 0, atLast = this.slide === data.slides.length - 1, scale = Math.min(
      (this.availableWidth || data.canvasSize.width) / data.canvasSize.width,
      (this.availableHeight || data.canvasSize.height) / data.canvasSize.height
    ), width = data.canvasSize.width * scale;
    return this.stageNode && (this.stageNode.style.transform = `scale(${scale})`, this.stageNode.setAttribute("aria-label", this.t("pptx.slide", { n: this.slide + 1 }))), html`<style>
				${this.fontCss}
			</style>
			<p class="hint">${this.t("pptx.readingView")}</p>
			<nav aria-label=${this.t("pptx.navigation")}>
				<button
					type="button"
					aria-disabled=${String(atFirst)}
					tabindex=${atFirst ? -1 : nothing}
					@click=${() => this.move(-1)}
				>
					${this.t("pptx.previous")}
				</button>
				<span role="status"
					>${this.t("pptx.slideOf", { n: this.slide + 1, total: data.slides.length })}${slide.hidden ? ` ${this.t("pptx.hidden")}` : ""}</span
				>
				<button
					type="button"
					aria-disabled=${String(atLast)}
					tabindex=${atLast ? -1 : nothing}
					@click=${() => this.move(1)}
				>
					${this.t("pptx.next")}
				</button>
			</nav>
			<div class="stage">
				<div
					class="stage-frame"
					tabindex="0"
					role="group"
					aria-label=${this.t("pptx.canvas")}
					@keydown=${this.navigate}
					style=${styleMap({ width: `${width}px`, height: `${data.canvasSize.height * scale}px` })}
				>
					${this.stageNode}
				</div>
			</div>
			<details>
				<summary>${this.t("pptx.slideText")}</summary>
				<pre>
${slide.elements.filter((element) => "text" in element && element.text).map((element) => "text" in element ? element.text : "").join(`

`)}</pre>
			</details>
			${slide.notes ? html`<details>
							<summary>${this.t("pptx.notes")}</summary>
							<pre>${slide.notes}</pre>
						</details>` : nothing}
			${this.warnings.length ? html`<details open>
							<summary>${this.t("pptx.warnings")}</summary>
							<ul>
								${this.warnings.map((warning) => html`<li>${warning}</li>`)}
							</ul>
						</details>` : nothing}`;
  }
}, defineTeamsPresentationPreview = definer(
  "teams-presentation-preview",
  () => TeamsPresentationPreview
);

export { TeamsPresentationPreview, defineTeamsPresentationPreview };
