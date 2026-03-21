import PptxGenJSModule from "pptxgenjs";

const PptxGenJS = (PptxGenJSModule as any).default ?? PptxGenJSModule;
import { readFileSync, writeFileSync } from "fs";
import { resolve } from "path";
import type { Presentation, Slide, SlideMeta } from "../src/types";

// LAYOUT_WIDE = 13.33" x 7.5"
const SW = 13.33;
const SH = 7.5;
const MARGIN = 1.0;
const CW = SW - 2 * MARGIN; // 11.33" usable content width
const CX = MARGIN;

function cx(w: number): number {
  return (SW - w) / 2;
}

const THEME_PALETTES: Record<string, { bg: string; fg: string; muted: string; heading: string; surface: string }> = {
  dark: { bg: "0A0A0F", fg: "E0E0EA", muted: "7878A0", heading: "FFFFFF", surface: "18182A" },
  light: { bg: "FAFAFA", fg: "1A1A2E", muted: "64648A", heading: "0A0A1A", surface: "F0F0F5" },
  corporate: { bg: "0F172A", fg: "E2E8F0", muted: "94A3B8", heading: "F8FAFC", surface: "1E293B" },
  creative: { bg: "1A0533", fg: "EDE9FE", muted: "A78BFA", heading: "FFFFFF", surface: "2D0A50" },
  "minimal-swiss": { bg: "F4F4F5", fg: "27272A", muted: "71717A", heading: "09090B", surface: "FFFFFF" },
  "neo-brutal": { bg: "FFDF00", fg: "000000", muted: "333333", heading: "000000", surface: "FFFFFF" },
  "editorial-nature": { bg: "E8ECE7", fg: "3A4038", muted: "6B7368", heading: "1E241C", surface: "F4F6F3" },
  "pitch-dark": { bg: "050505", fg: "E5E5E5", muted: "888888", heading: "FFFFFF", surface: "141414" }
};

interface ThemeColors {
  bg: string;
  fg: string;
  muted: string;
  heading: string;
  surface: string;
  brand: string;
}

function getColors(meta: SlideMeta): ThemeColors {
  const palette = THEME_PALETTES[meta.theme] ?? THEME_PALETTES.dark;
  return { ...palette, brand: meta.brandColor.replace("#", "") };
}

function addTitleSlide(pres: any, slide: Slide & { type: "title" }, colors: ThemeColors): void {
  const s = pres.addSlide();
  s.background = { color: colors.bg };

  const accentW = 1.2;
  s.addShape(pres.ShapeType.rect, {
    x: cx(accentW),
    y: 2.8,
    w: accentW,
    h: 0.05,
    fill: { color: colors.brand },
  });

  s.addText(slide.title, {
    x: CX,
    y: 3.0,
    w: CW,
    fontSize: 44,
    fontFace: "Arial",
    bold: true,
    color: colors.heading,
    align: "center",
  });

  if (slide.subtitle) {
    const subW = 9.0;
    s.addText(slide.subtitle, {
      x: cx(subW),
      y: 4.2,
      w: subW,
      fontSize: 20,
      fontFace: "Arial",
      color: colors.muted,
      align: "center",
    });
  }

  if (slide.notes) s.addNotes(slide.notes);
}

function addSectionSlide(pres: any, slide: Slide & { type: "section" }, colors: ThemeColors): void {
  const s = pres.addSlide();
  s.background = { color: colors.surface };

  s.addText("SECTION", {
    x: CX,
    y: 2.5,
    w: CW,
    fontSize: 12,
    fontFace: "Arial",
    color: colors.brand,
    align: "center",
    charSpacing: 6,
  });

  s.addText(slide.title, {
    x: CX,
    y: 3.0,
    w: CW,
    fontSize: 40,
    fontFace: "Arial",
    bold: true,
    color: colors.heading,
    align: "center",
  });

  if (slide.subtitle) {
    const subW = 9.0;
    s.addText(slide.subtitle, {
      x: cx(subW),
      y: 4.2,
      w: subW,
      fontSize: 18,
      fontFace: "Arial",
      color: colors.muted,
      align: "center",
    });
  }

  if (slide.notes) s.addNotes(slide.notes);
}

function addContentSlide(pres: any, slide: Slide & { type: "content" }, colors: ThemeColors): void {
  const s = pres.addSlide();
  s.background = { color: colors.bg };

  s.addText(slide.title, {
    x: CX,
    y: 0.6,
    w: CW,
    fontSize: 30,
    fontFace: "Arial",
    bold: true,
    color: colors.heading,
  });

  const bulletText = slide.bullets.map((b) => ({
    text: b,
    options: { fontSize: 18, fontFace: "Arial" as const, color: colors.fg, bullet: { color: colors.brand }, breakLine: true as const },
  }));

  s.addText(bulletText, {
    x: CX,
    y: 1.6,
    w: CW,
    h: 5.0,
    valign: "top",
    lineSpacingMultiple: 1.5,
  });

  if (slide.notes) s.addNotes(slide.notes);
}

function addTwoColumnSlide(pres: any, slide: Slide & { type: "two-column" }, colors: ThemeColors): void {
  const s = pres.addSlide();
  s.background = { color: colors.bg };

  s.addText(slide.title, {
    x: CX,
    y: 0.6,
    w: CW,
    fontSize: 30,
    fontFace: "Arial",
    bold: true,
    color: colors.heading,
  });

  const colW = 5.2;
  const gap = 0.5;
  const totalW = colW * 2 + gap;
  const leftX = cx(totalW);
  const rightX = leftX + colW + gap;
  const colPad = 0.35;
  const colY = 1.7;
  const colH = 4.8;

  // Left column bg
  s.addShape(pres.ShapeType.roundRect, {
    x: leftX, y: colY, w: colW, h: colH,
    fill: { color: colors.surface }, rectRadius: 0.15,
  });
  s.addText(slide.left.heading, {
    x: leftX + colPad, y: colY + 0.25, w: colW - colPad * 2,
    fontSize: 20, fontFace: "Arial", bold: true, color: colors.brand,
  });
  const leftBullets = slide.left.bullets.map((b) => ({
    text: b,
    options: { fontSize: 16, fontFace: "Arial" as const, color: colors.fg, bullet: { color: colors.brand }, breakLine: true as const },
  }));
  s.addText(leftBullets, {
    x: leftX + colPad, y: colY + 1.1, w: colW - colPad * 2, h: colH - 1.5,
    valign: "top" as const, lineSpacingMultiple: 1.4,
  });

  // Right column bg
  s.addShape(pres.ShapeType.roundRect, {
    x: rightX, y: colY, w: colW, h: colH,
    fill: { color: colors.surface }, rectRadius: 0.15,
  });
  s.addText(slide.right.heading, {
    x: rightX + colPad, y: colY + 0.25, w: colW - colPad * 2,
    fontSize: 20, fontFace: "Arial", bold: true, color: colors.brand,
  });
  const rightBullets = slide.right.bullets.map((b) => ({
    text: b,
    options: { fontSize: 16, fontFace: "Arial" as const, color: colors.fg, bullet: { color: colors.brand }, breakLine: true as const },
  }));
  s.addText(rightBullets, {
    x: rightX + colPad, y: colY + 1.1, w: colW - colPad * 2, h: colH - 1.5,
    valign: "top" as const, lineSpacingMultiple: 1.4,
  });

  if (slide.notes) s.addNotes(slide.notes);
}

function addImageSlide(pres: any, slide: Slide & { type: "image" }, colors: ThemeColors): void {
  const s = pres.addSlide();
  s.background = { color: colors.bg };

  s.addText(slide.title, {
    x: CX,
    y: 0.4,
    w: CW,
    fontSize: 30,
    fontFace: "Arial",
    bold: true,
    color: colors.heading,
    align: "center",
  });

  const imgW = 9.0;
  const imgH = 4.5;
  const imgX = cx(imgW);
  const imgY = 1.4;

  s.addImage({
    path: slide.imageUrl,
    x: imgX,
    y: imgY,
    w: imgW,
    h: imgH,
    rounding: true,
  });

  if (slide.caption) {
    s.addText(slide.caption, {
      x: CX,
      y: imgY + imgH + 0.2,
      w: CW,
      fontSize: 14,
      fontFace: "Arial",
      italic: true,
      color: colors.muted,
      align: "center",
    });
  }

  if (slide.notes) s.addNotes(slide.notes);
}

function addQuoteSlide(pres: any, slide: Slide & { type: "quote" }, colors: ThemeColors): void {
  const s = pres.addSlide();
  s.background = { color: colors.bg };

  s.addText("\u201C", {
    x: cx(2.0),
    y: 1.2,
    w: 2.0,
    fontSize: 120,
    fontFace: "Georgia",
    color: colors.brand,
    transparency: 60,
    align: "center",
  });

  const quoteW = 10.0;
  s.addText(slide.quote, {
    x: cx(quoteW),
    y: 2.5,
    w: quoteW,
    fontSize: 26,
    fontFace: "Georgia",
    italic: true,
    color: colors.heading,
    align: "center",
    lineSpacingMultiple: 1.4,
  });

  if (slide.attribution) {
    s.addText("\u2014 " + slide.attribution, {
      x: cx(quoteW),
      y: 4.8,
      w: quoteW,
      fontSize: 16,
      fontFace: "Arial",
      color: colors.muted,
      align: "center",
    });
  }

  if (slide.notes) s.addNotes(slide.notes);
}

function addStatSlide(pres: any, slide: Slide & { type: "stat" }, colors: ThemeColors): void {
  const s = pres.addSlide();
  s.background = { color: colors.bg };

  s.addText(slide.title, {
    x: CX,
    y: 0.6,
    w: CW,
    fontSize: 30,
    fontFace: "Arial",
    bold: true,
    color: colors.heading,
    align: "center",
  });

  const count = slide.stats.length;
  const cardW = count <= 2 ? 4.5 : 3.4;
  const gap = 0.5;
  const totalW = count * cardW + (count - 1) * gap;
  let startX = cx(totalW);
  const cardY = 2.0;
  const cardH = 3.8;

  for (const stat of slide.stats) {
    s.addShape(pres.ShapeType.roundRect, {
      x: startX, y: cardY, w: cardW, h: cardH,
      fill: { color: colors.surface },
      rectRadius: 0.2,
      line: { color: colors.surface, width: 1 },
    });

    s.addText(stat.value, {
      x: startX,
      y: cardY + 0.8,
      w: cardW,
      fontSize: 44,
      fontFace: "Arial",
      bold: true,
      color: colors.brand,
      align: "center",
    });

    s.addText(stat.label, {
      x: startX + 0.4,
      y: cardY + 2.2,
      w: cardW - 0.8,
      fontSize: 15,
      fontFace: "Arial",
      color: colors.muted,
      align: "center",
      lineSpacingMultiple: 1.3,
    });

    startX += cardW + gap;
  }

  if (slide.notes) s.addNotes(slide.notes);
}

function addClosingSlide(pres: any, slide: Slide & { type: "closing" }, colors: ThemeColors): void {
  const s = pres.addSlide();
  s.background = { color: colors.bg };

  const accentW = 1.2;
  s.addShape(pres.ShapeType.rect, {
    x: cx(accentW),
    y: 2.2,
    w: accentW,
    h: 0.05,
    fill: { color: colors.brand },
  });

  s.addText(slide.title, {
    x: CX,
    y: 2.4,
    w: CW,
    fontSize: 44,
    fontFace: "Arial",
    bold: true,
    color: colors.heading,
    align: "center",
  });

  if (slide.subtitle) {
    const subW = 9.0;
    s.addText(slide.subtitle, {
      x: cx(subW),
      y: 3.6,
      w: subW,
      fontSize: 20,
      fontFace: "Arial",
      color: colors.muted,
      align: "center",
    });
  }

  if (slide.contactInfo?.length) {
    const contactText = slide.contactInfo.join("   \u00B7   ");
    const contactW = 9.0;
    s.addText(contactText, {
      x: cx(contactW),
      y: 4.8,
      w: contactW,
      fontSize: 14,
      fontFace: "Arial",
      color: colors.muted,
      align: "center",
    });
  }

  if (slide.notes) s.addNotes(slide.notes);
}

// ─── Main ─────────────────────────────────────────────────────

const slideRenderers: Record<string, (pres: any, slide: any, colors: ThemeColors) => void> = {
  title: addTitleSlide,
  section: addSectionSlide,
  content: addContentSlide,
  "two-column": addTwoColumnSlide,
  image: addImageSlide,
  quote: addQuoteSlide,
  stat: addStatSlide,
  closing: addClosingSlide,
};

async function main() {
  const outputArg = process.argv.find((a) => a.startsWith("--output="));
  const outputPath = outputArg ? outputArg.split("=")[1] : resolve(process.cwd(), "presentation.pptx");

  const jsonPath = resolve(process.cwd(), "src/slides.json");
  const raw = readFileSync(jsonPath, "utf-8");
  const presentation: Presentation = JSON.parse(raw);

  const colors = getColors(presentation.meta);

  const pres = new PptxGenJS();
  pres.layout = "LAYOUT_WIDE";
  pres.title = presentation.meta.title;
  pres.author = presentation.meta.author;

  for (const slide of presentation.slides) {
    const renderer = slideRenderers[slide.type];
    if (renderer) {
      renderer(pres, slide, colors);
    } else {
      console.warn(`Skipping unknown slide type: ${slide.type}`);
    }
  }

  const data = await pres.write({ outputType: "nodebuffer" });
  writeFileSync(outputPath, data as Buffer);
  console.log(`Exported ${presentation.slides.length} slides to ${outputPath}`);
}

main().catch((err) => {
  console.error("Export failed:", err);
  process.exit(1);
});
