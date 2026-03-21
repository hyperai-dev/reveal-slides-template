import type { Slide, Presentation } from "./types";

function escapeHtml(text: string): string {
  const div = document.createElement("div");
  div.textContent = text;
  return div.innerHTML;
}

function renderTitleSlide(slide: Slide & { type: "title" }): string {
  return `
    <section data-slide-type="title">
      <div class="slide-title-layout">
        <div class="slide-title-accent"></div>
        <h1 class="slide-main-title">${escapeHtml(slide.title)}</h1>
        ${slide.subtitle ? `<p class="slide-subtitle">${escapeHtml(slide.subtitle)}</p>` : ""}
      </div>
      ${slide.notes ? `<aside class="notes">${escapeHtml(slide.notes)}</aside>` : ""}
    </section>
  `;
}

function renderSectionSlide(slide: Slide & { type: "section" }): string {
  return `
    <section data-slide-type="section">
      <div class="slide-section-layout">
        <span class="slide-section-label">Section</span>
        <h2 class="slide-section-title">${escapeHtml(slide.title)}</h2>
        ${slide.subtitle ? `<p class="slide-section-subtitle">${escapeHtml(slide.subtitle)}</p>` : ""}
      </div>
      ${slide.notes ? `<aside class="notes">${escapeHtml(slide.notes)}</aside>` : ""}
    </section>
  `;
}

function renderContentSlide(slide: Slide & { type: "content" }): string {
  const bullets = slide.bullets
    .map((b) => `<li class="slide-bullet"><span class="bullet-marker"></span>${escapeHtml(b)}</li>`)
    .join("\n");
  return `
    <section data-slide-type="content">
      <div class="slide-content-layout">
        <h2 class="slide-heading">${escapeHtml(slide.title)}</h2>
        <ul class="slide-bullets">${bullets}</ul>
      </div>
      ${slide.notes ? `<aside class="notes">${escapeHtml(slide.notes)}</aside>` : ""}
    </section>
  `;
}

function renderTwoColumnSlide(slide: Slide & { type: "two-column" }): string {
  const leftBullets = slide.left.bullets
    .map((b) => `<li class="slide-bullet"><span class="bullet-marker"></span>${escapeHtml(b)}</li>`)
    .join("\n");
  const rightBullets = slide.right.bullets
    .map((b) => `<li class="slide-bullet"><span class="bullet-marker"></span>${escapeHtml(b)}</li>`)
    .join("\n");
  return `
    <section data-slide-type="two-column">
      <div class="slide-content-layout">
        <h2 class="slide-heading">${escapeHtml(slide.title)}</h2>
        <div class="slide-columns">
          <div class="slide-column">
            <h3 class="slide-column-heading">${escapeHtml(slide.left.heading)}</h3>
            <ul class="slide-bullets">${leftBullets}</ul>
          </div>
          <div class="slide-column">
            <h3 class="slide-column-heading">${escapeHtml(slide.right.heading)}</h3>
            <ul class="slide-bullets">${rightBullets}</ul>
          </div>
        </div>
      </div>
      ${slide.notes ? `<aside class="notes">${escapeHtml(slide.notes)}</aside>` : ""}
    </section>
  `;
}

function renderImageSlide(slide: Slide & { type: "image" }): string {
  return `
    <section data-slide-type="image">
      <div class="slide-image-layout">
        <h2 class="slide-heading">${escapeHtml(slide.title)}</h2>
        <div class="slide-image-container">
          <img src="${escapeHtml(slide.imageUrl)}" alt="${escapeHtml(slide.title)}" class="slide-image" />
        </div>
        ${slide.caption ? `<p class="slide-caption">${escapeHtml(slide.caption)}</p>` : ""}
      </div>
      ${slide.notes ? `<aside class="notes">${escapeHtml(slide.notes)}</aside>` : ""}
    </section>
  `;
}

function renderQuoteSlide(slide: Slide & { type: "quote" }): string {
  return `
    <section data-slide-type="quote">
      <div class="slide-quote-layout">
        <div class="slide-quote-mark">\u201C</div>
        <blockquote class="slide-quote">${escapeHtml(slide.quote)}</blockquote>
        ${slide.attribution ? `<cite class="slide-attribution">\u2014 ${escapeHtml(slide.attribution)}</cite>` : ""}
      </div>
      ${slide.notes ? `<aside class="notes">${escapeHtml(slide.notes)}</aside>` : ""}
    </section>
  `;
}

function renderStatSlide(slide: Slide & { type: "stat" }): string {
  const stats = slide.stats
    .map(
      (s) => `
      <div class="slide-stat-card">
        <div class="slide-stat-value">${escapeHtml(s.value)}</div>
        <div class="slide-stat-label">${escapeHtml(s.label)}</div>
      </div>
    `
    )
    .join("\n");
  return `
    <section data-slide-type="stat">
      <div class="slide-content-layout">
        <h2 class="slide-heading">${escapeHtml(slide.title)}</h2>
        <div class="slide-stats-grid">${stats}</div>
      </div>
      ${slide.notes ? `<aside class="notes">${escapeHtml(slide.notes)}</aside>` : ""}
    </section>
  `;
}

function renderClosingSlide(slide: Slide & { type: "closing" }): string {
  const contacts = slide.contactInfo
    ? slide.contactInfo.map((c) => `<span class="slide-contact-item">${escapeHtml(c)}</span>`).join("\n")
    : "";
  return `
    <section data-slide-type="closing">
      <div class="slide-title-layout">
        <div class="slide-title-accent"></div>
        <h1 class="slide-main-title">${escapeHtml(slide.title)}</h1>
        ${slide.subtitle ? `<p class="slide-subtitle">${escapeHtml(slide.subtitle)}</p>` : ""}
        ${contacts ? `<div class="slide-contact-info">${contacts}</div>` : ""}
      </div>
      ${slide.notes ? `<aside class="notes">${escapeHtml(slide.notes)}</aside>` : ""}
    </section>
  `;
}

const renderers: Record<string, (slide: any) => string> = {
  title: renderTitleSlide,
  section: renderSectionSlide,
  content: renderContentSlide,
  "two-column": renderTwoColumnSlide,
  image: renderImageSlide,
  quote: renderQuoteSlide,
  stat: renderStatSlide,
  closing: renderClosingSlide,
};

export function renderSlides(presentation: Presentation): string {
  return presentation.slides
    .map((slide) => {
      const renderer = renderers[slide.type];
      if (!renderer) {
        console.warn(`Unknown slide type: ${slide.type}`);
        return "";
      }
      return renderer(slide);
    })
    .join("\n");
}

export function applyTheme(presentation: Presentation): void {
  const { theme, brandColor } = presentation.meta;
  document.documentElement.setAttribute("data-theme", theme);
  document.documentElement.style.setProperty("--brand-color", brandColor);
  document.title = presentation.meta.title;
}
