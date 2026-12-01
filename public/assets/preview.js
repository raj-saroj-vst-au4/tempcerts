/*
 * Certify preview: draws a .docx / .pptx / .pdf into the preview stage.
 * Heavy viewers are loaded on first use only:
 *   docx → vendor/docx-preview.min.js   pptx → vendor/pptx-preview.bundle.js   pdf → vendor/pdfjs (ES module)
 */
(function (root) {
  "use strict";

  const scripts = {};
  function loadScript(src) {
    if (!scripts[src]) {
      scripts[src] = new Promise((resolve, reject) => {
        const s = document.createElement("script");
        s.src = src;
        s.onload = resolve;
        s.onerror = () => {
          delete scripts[src];
          reject(new Error("The previewer couldn’t be loaded. Check the connection and try again."));
        };
        document.head.appendChild(s);
      });
    }
    return scripts[src];
  }

  let pdfjsPromise = null;
  function loadPdfjs() {
    if (!pdfjsPromise) {
      const base = document.baseURI;
      pdfjsPromise = import(new URL("vendor/pdfjs/pdf.min.mjs", base).href).then((lib) => {
        lib.GlobalWorkerOptions.workerSrc = new URL("vendor/pdfjs/pdf.worker.min.mjs", base).href;
        return lib;
      });
      pdfjsPromise.catch(() => (pdfjsPromise = null));
    }
    return pdfjsPromise;
  }

  /** Wrap {{placeholders}} found inside single text nodes in <mark class="ph">. */
  function highlightPlaceholders(container) {
    const walker = document.createTreeWalker(container, NodeFilter.SHOW_TEXT);
    const hits = [];
    while (walker.nextNode()) if (/\{\{[^{}]+\}\}/.test(walker.currentNode.nodeValue)) hits.push(walker.currentNode);
    for (const node of hits) {
      const frag = document.createDocumentFragment();
      const parts = node.nodeValue.split(/(\{\{[^{}]+\}\})/);
      for (const part of parts) {
        if (!part) continue;
        if (/^\{\{[^{}]+\}\}$/.test(part)) {
          const m = document.createElement("mark");
          m.className = "ph";
          m.textContent = part;
          frag.appendChild(m);
        } else frag.appendChild(document.createTextNode(part));
      }
      node.parentNode.replaceChild(frag, node);
    }
  }

  const innerWidth = (el) => {
    const cs = getComputedStyle(el);
    return el.clientWidth - parseFloat(cs.paddingLeft) - parseFloat(cs.paddingRight);
  };

  /* ---------- PDF ---------- */
  async function renderPdf(target, bytes, width, opts) {
    const pdfjs = await loadPdfjs();
    // pdf.js transfers the buffer to its worker, so give it a copy.
    const task = pdfjs.getDocument({ data: new Uint8Array(bytes).slice(), isEvalSupported: false });
    const doc = await task.promise;
    try {
      const maxPages = Math.min(doc.numPages, 4);
      const boxes = opts.fieldBoxes || [];
      for (let i = 1; i <= maxPages; i++) {
        const page = await doc.getPage(i);
        const base = page.getViewport({ scale: 1 });
        const scale = width / base.width;
        const viewport = page.getViewport({ scale });
        const dpr = Math.min(window.devicePixelRatio || 1, 2);
        const canvas = document.createElement("canvas");
        canvas.className = "sheet";
        canvas.width = Math.floor(viewport.width * dpr);
        canvas.height = Math.floor(viewport.height * dpr);
        canvas.style.width = `${Math.floor(viewport.width)}px`;
        canvas.style.height = `${Math.floor(viewport.height)}px`;
        const wrap = document.createElement("div");
        wrap.className = "page-wrap";
        // Geometry the field editor needs to turn mouse positions into PDF points
        wrap.dataset.page = String(i - 1);
        wrap.dataset.scale = String(viewport.width / base.width);
        wrap.dataset.pageHeight = String(base.height);
        wrap.appendChild(canvas);
        target.appendChild(wrap);
        await page.render({ canvasContext: canvas.getContext("2d"), viewport, transform: dpr !== 1 ? [dpr, 0, 0, dpr, 0, 0] : null }).promise;

        for (const b of boxes.filter((bx) => bx.page === i - 1)) {
          const k = viewport.width / b.pageWidth;
          const el = document.createElement("div");
          el.className = "field-box";
          el.style.left = `${b.x * k}px`;
          el.style.top = `${(b.pageHeight - b.y - b.height) * k}px`;
          el.style.width = `${b.width * k}px`;
          el.style.height = `${b.height * k}px`;
          el.dataset.name = b.name;
          el.title = `Field: ${b.name}`;
          const label = document.createElement("span");
          label.className = "pointer-events-none truncate px-1";
          label.textContent = b.name;
          const handle = document.createElement("span");
          handle.className = "handle";
          handle.setAttribute("aria-hidden", "true");
          el.append(label, handle);
          wrap.appendChild(el);
        }
      }
      return doc.numPages > maxPages ? `Showing the first ${maxPages} of ${doc.numPages} pages.` : "";
    } finally {
      task.destroy();
    }
  }

  /* ---------- Word ---------- */
  async function renderDocx(target, bytes, width, opts) {
    await loadScript("vendor/docx-preview.min.js");
    const scaler = document.createElement("div");
    scaler.className = "scaler";
    target.appendChild(scaler);
    await root.docx.renderAsync(new Blob([bytes]), scaler, scaler, {
      className: "docx",
      inWrapper: false,
      breakPages: true,
      ignoreLastRenderedPageBreak: true,
      experimental: true,
      renderHeaders: true,
      renderFooters: true,
    });
    if (opts.highlight) highlightPlaceholders(scaler);
    // Pages render at real size (e.g. 1123px for A4 landscape); scale them to fit.
    const natural = Math.max(...Array.from(scaler.querySelectorAll("section.docx")).map((s) => s.offsetWidth), 1);
    const scale = Math.min(1, width / natural);
    scaler.style.width = `${natural}px`;
    scaler.style.transform = `scale(${scale})`;
    target.style.height = `${Math.ceil(scaler.offsetHeight * scale)}px`;
    return "Word preview is close to, but not exactly, what Word shows. Download the test certificate to check fonts and spacing.";
  }

  /* ---------- PowerPoint ---------- */
  function slideRatio(bytes) {
    try {
      const xml = new root.PizZip(bytes).file("ppt/presentation.xml").asText();
      const m = /<p:sldSz[^>]*\bcx="(\d+)"[^>]*\bcy="(\d+)"/.exec(xml);
      if (m) return Number(m[2]) / Number(m[1]);
    } catch (e) {
      /* fall through */
    }
    return 9 / 16;
  }
  async function renderPptx(target, bytes, width, opts) {
    await loadScript("vendor/pptx-preview.bundle.js");
    const holder = document.createElement("div");
    holder.className = "sheet";
    target.appendChild(holder);
    const height = Math.round(width * slideRatio(bytes));
    const viewer = root.pptxPreview.init(holder, { width, height, mode: "list" });
    await viewer.preview(new Uint8Array(bytes).slice().buffer);
    if (opts.highlight) highlightPlaceholders(holder);
    return "PowerPoint preview is close to, but not exactly, what PowerPoint shows. Download the test certificate to check fonts and spacing.";
  }

  let seq = 0;
  /**
   * Render into the stage. Draws off-screen first and swaps in, so the old preview stays
   * visible while the new one is prepared. Returns a note to show under the preview.
   * opts: { kind, bytes, highlight?, fieldBoxes? }
   */
  async function render(stage, opts) {
    const mine = ++seq;
    const width = Math.max(200, Math.floor(innerWidth(stage)));
    const next = document.createElement("div");
    next.style.cssText = "position:absolute;left:-99999px;top:0;visibility:hidden;";
    next.style.width = `${width}px`;
    document.body.appendChild(next);
    try {
      const fn = opts.kind === "pdf" ? renderPdf : opts.kind === "docx" ? renderDocx : renderPptx;
      const note = await fn(next, opts.bytes, width, opts);
      if (mine !== seq) return null; // a newer render superseded this one
      next.style.cssText = `position:relative;width:${width}px;${next.style.height ? `height:${next.style.height};` : ""}`;
      stage.replaceChildren(next);
      return note || "";
    } finally {
      if (next.parentNode === document.body) next.remove();
    }
  }

  function showError(stage, message) {
    seq++;
    const el = document.createElement("div");
    el.className = "preview-error";
    el.textContent = message;
    stage.replaceChildren(el);
  }

  root.CertifyPreview = { render, showError };
})(window);
