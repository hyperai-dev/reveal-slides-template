# Reveal Slides Template

A Vite + reveal.js presentation template powered by a JSON data model. Designed for use in the Hyper AI sandbox.

## Quick Start

```bash
pnpm install
pnpm dev
```

Open `http://localhost:3000` to see the presentation.

## Edit Slides

All slide content lives in `src/slides.json`. Edit this file and Vite HMR will refresh the preview.

## Themes

Set `meta.theme` in `slides.json` to one of: `dark`, `light`, `corporate`, `creative`.

Set `meta.brandColor` to any hex color to customize the accent.

## Export to PowerPoint

```bash
pnpm export:pptx
```

Outputs `presentation.pptx` in the project root. Custom path:

```bash
pnpm export:pptx -- --output=/path/to/output.pptx
```

## Slide Types

- `title` — Title slide with optional subtitle
- `section` — Section divider
- `content` — Heading with bullet points
- `two-column` — Side-by-side comparison
- `image` — Image with caption
- `quote` — Blockquote with attribution
- `stat` — Stats/metrics cards
- `closing` — Thank you / closing with contact info
