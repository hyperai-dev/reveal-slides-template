export interface SlideMeta {
  title: string;
  author: string;
  theme: "dark" | "light" | "corporate" | "creative" | "minimal-swiss" | "neo-brutal" | "editorial-nature" | "pitch-dark";
  brandColor: string;
  fontHeading?: string;
  fontBody?: string;
}

export interface TitleSlide {
  type: "title";
  title: string;
  subtitle?: string;
  notes?: string;
}

export interface SectionSlide {
  type: "section";
  title: string;
  subtitle?: string;
  notes?: string;
}

export interface ContentSlide {
  type: "content";
  title: string;
  bullets: string[];
  notes?: string;
}

export interface TwoColumnSlide {
  type: "two-column";
  title: string;
  left: { heading: string; bullets: string[] };
  right: { heading: string; bullets: string[] };
  notes?: string;
}

export interface ImageSlide {
  type: "image";
  title: string;
  imageUrl: string;
  caption?: string;
  notes?: string;
}

export interface QuoteSlide {
  type: "quote";
  quote: string;
  attribution?: string;
  notes?: string;
}

export interface StatSlide {
  type: "stat";
  title: string;
  stats: { value: string; label: string }[];
  notes?: string;
}

export interface ClosingSlide {
  type: "closing";
  title: string;
  subtitle?: string;
  contactInfo?: string[];
  notes?: string;
}

export type Slide =
  | TitleSlide
  | SectionSlide
  | ContentSlide
  | TwoColumnSlide
  | ImageSlide
  | QuoteSlide
  | StatSlide
  | ClosingSlide;

export interface Presentation {
  meta: SlideMeta;
  slides: Slide[];
}
