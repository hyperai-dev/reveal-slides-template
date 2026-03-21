import Reveal from "reveal.js";
import "reveal.js/dist/reveal.css";
import "./styles.css";
import presentationData from "./slides.json";
import { renderSlides, applyTheme } from "./renderer";
import { exportToPptx } from "./export-browser";
import type { Presentation } from "./types";

const presentation = presentationData as Presentation;

applyTheme(presentation);

const slidesRoot = document.getElementById("slides-root");
if (slidesRoot) {
  slidesRoot.innerHTML = renderSlides(presentation);
}

const deck = new Reveal({
  hash: true,
  controls: false,
  progress: true,
  center: false,
  transition: "slide",
  transitionSpeed: "default",
  backgroundTransition: "fade",
  width: 1920,
  height: 1080,
  margin: 0,
  minScale: 0.1,
  maxScale: 3.0,
  slideNumber: false,
});

deck.initialize().then(() => {
  const counter = document.getElementById("tb-counter");
  const prevBtn = document.getElementById("tb-prev");
  const nextBtn = document.getElementById("tb-next");
  const downloadBtn = document.getElementById("tb-download");

  function updateCounter() {
    if (!counter) return;
    const indices = deck.getIndices();
    const total = deck.getTotalSlides();
    counter.textContent = `${indices.h + 1} / ${total}`;
  }

  updateCounter();
  deck.on("slidechanged", updateCounter);

  prevBtn?.addEventListener("click", () => deck.prev());
  nextBtn?.addEventListener("click", () => deck.next());

  downloadBtn?.addEventListener("click", async () => {
    downloadBtn.classList.add("tb-loading");
    try {
      await exportToPptx(presentation);
    } finally {
      downloadBtn.classList.remove("tb-loading");
    }
  });

  const toolbar = document.getElementById("slide-toolbar");
  let hideTimeout: ReturnType<typeof setTimeout>;

  function showToolbar() {
    toolbar?.classList.remove("tb-hidden");
    clearTimeout(hideTimeout);
    hideTimeout = setTimeout(() => toolbar?.classList.add("tb-hidden"), 3000);
  }

  document.addEventListener("mousemove", showToolbar);
  document.addEventListener("keydown", showToolbar);
  showToolbar();
});
