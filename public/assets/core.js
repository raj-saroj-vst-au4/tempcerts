/*
 * Certify core: template inspection, Excel template/data handling and certificate
 * generation. No DOM access here, so it can be unit-tested in Node.
 *
 * Globals expected: PizZip, Docxtemplater, DocxInspectModule, XLSX, PDFLib, JSZip, fontkit,
 *                   DOMParser, XMLSerializer (native in browsers; @xmldom/xmldom in tests)
 */
(function (root) {
  "use strict";

  const DELIMITERS = { start: "{{", end: "}}" };
  // Images become a one-page PDF on upload, then fields are placed on them with the mouse.
  const EXT = { docx: "docx", pptx: "pptx", pdf: "pdf", png: "pdf", jpg: "pdf", jpeg: "pdf" };
  const IMAGE_EXT = /\.(png|jpe?g)$/i;

  /** Normalise a placeholder / column name so "  Student   name " matches "student name". */
  function norm(s) {
    return String(s == null ? "" : s).replace(/\s+/g, " ").trim().toLowerCase();
  }

  function kindFromName(fileName) {
    const ext = String(fileName).split(".").pop().toLowerCase();
    return EXT[ext] || null;
  }

  function uniqueByNorm(list) {
    const seen = new Set();
    const out = [];
    for (const raw of list) {
      const label = String(raw).replace(/\s+/g, " ").trim();
      const key = norm(label);
      if (!key || seen.has(key)) continue;
      seen.add(key);
      out.push(label);
    }
    return out;
  }

  /* ---------------- Word / PowerPoint ---------------- */

  // Tags are looked up case- and whitespace-insensitively: {{ Student Name }} == "student name".
  function docxParser(tag) {
    const key = norm(tag);
    return {
      get(scope) {
        if (key === ".") return scope;
        if (scope == null || typeof scope !== "object") return undefined;
        return scope[key];
      },
    };
  }

  function docxOptions(extra) {
    return Object.assign(
      {
        delimiters: DELIMITERS,
        paragraphLoop: true,
        linebreaks: true,
        parser: docxParser,
        nullGetter: () => "",
      },
      extra || {}
    );
  }

  /** Turn docxtemplater's error object into readable sentences. */
  function explainDocxError(err) {
    const list = (err && err.properties && err.properties.errors) || [err];
    const msgs = list.map((e) => {
      const p = (e && e.properties) || {};
      const where = p.xtag ? ` near “${p.xtag}”` : "";
      switch (p.id) {
        case "unclosed_tag":
          return `A placeholder is opened with {{ but never closed${where}.`;
        case "unopened_tag":
          return `A placeholder is closed with }} but never opened${where}.`;
        case "duplicate_open_tag":
          return `Found {{{{ — a placeholder was opened twice${where}.`;
        case "duplicate_close_tag":
          return `Found }}}} — a placeholder was closed twice${where}.`;
        default:
          return p.explanation || (e && e.message) || "The template could not be read.";
      }
    });
    return Array.from(new Set(msgs));
  }

  function inspectOffice(buffer) {
    let zip;
    try {
      zip = new PizZip(buffer);
    } catch (e) {
      throw userError(["This file is not a valid Word or PowerPoint document."]);
    }
    const inspect = new DocxInspectModule();
    try {
      // Constructing with options compiles the template; InspectModule records every tag.
      new Docxtemplater(zip, docxOptions({ modules: [inspect] }));
    } catch (e) {
      throw userError(explainDocxError(e));
    }
    return uniqueByNorm(Object.keys(inspect.getAllTags()));
  }

  function renderOffice(buffer, data) {
    const doc = new Docxtemplater(new PizZip(buffer), docxOptions());
    doc.render(data);
    return doc.getZip().generate({ type: "uint8array", compression: "DEFLATE" });
  }

  /* ---------------- Word / PowerPoint XML edits ---------------- */

  const NS = {
    w: "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    a: "http://schemas.openxmlformats.org/drawingml/2006/main",
    p: "http://schemas.openxmlformats.org/presentationml/2006/main",
    wps: "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
    xml: "http://www.w3.org/XML/1998/namespace",
  };
  const PLACEHOLDER_RE = /\{\{[^{}]+\}\}/;
  // Children of w:pPr / w:tcPr that must come AFTER w:jc / w:vAlign (OOXML schema order).
  const AFTER_JC = new Set(["textDirection", "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr", "pPrChange"]);
  const AFTER_VALIGN = new Set(["hideMark", "headers", "cellIns", "cellDel", "cellMerge", "tcPrChange"]);

  function officeXmlFiles(zip, kind) {
    const re = kind === "docx" ? /^word\/(document|header\d*|footer\d*)\.xml$/ : /^ppt\/slides\/slide\d+\.xml$/;
    return Object.keys(zip.files).filter((n) => re.test(n));
  }
  function childNS(parent, ns, local) {
    for (let c = parent.firstChild; c; c = c.nextSibling) if (c.nodeType === 1 && c.namespaceURI === ns && c.localName === local) return c;
    return null;
  }
  function closestNS(el, ns, local) {
    for (let n = el.parentNode; n && n.nodeType === 1; n = n.parentNode) if (n.namespaceURI === ns && n.localName === local) return n;
    return null;
  }
  function insertBeforeFirst(parent, el, laterNames) {
    for (let c = parent.firstChild; c; c = c.nextSibling) {
      if (c.nodeType === 1 && laterNames.has(c.localName)) return parent.insertBefore(el, c);
    }
    return parent.appendChild(el);
  }
  function ensureFirstChild(parent, ns, qname) {
    const local = qname.split(":")[1];
    let el = childNS(parent, ns, local);
    if (!el) {
      el = parent.ownerDocument.createElementNS(ns, qname);
      parent.insertBefore(el, parent.firstChild);
    }
    return el;
  }
  /** Text elements (w:t / a:t) whose nearest paragraph is `para` (skips paragraphs nested in text boxes). */
  function ownTexts(para, ns) {
    return Array.from(para.getElementsByTagNameNS(ns, "t")).filter((t) => closestNS(t, ns, "p") === para);
  }
  function editOfficeXml(buffer, kind, fn) {
    const zip = new PizZip(buffer);
    let changed = 0;
    for (const name of officeXmlFiles(zip, kind)) {
      const original = zip.file(name).asText();
      const doc = new DOMParser().parseFromString(original, "application/xml");
      const n = fn(doc);
      if (!n) continue;
      changed += n;
      let out = new XMLSerializer().serializeToString(doc);
      const decl = /^<\?xml[^>]*\?>\s*/.exec(original);
      if (decl && !/^<\?xml/.test(out)) out = decl[0] + out;
      zip.file(name, out);
    }
    return { changed, buffer: changed ? zip.generate({ type: "arraybuffer", compression: "DEFLATE" }) : buffer };
  }

  /** Centre every paragraph holding a {{placeholder}}, and the text box / table cell around it. */
  function centerDocx(doc) {
    let n = 0;
    for (const p of Array.from(doc.getElementsByTagNameNS(NS.w, "p"))) {
      if (!PLACEHOLDER_RE.test(ownTexts(p, NS.w).map((t) => t.textContent).join(""))) continue;
      const pPr = ensureFirstChild(p, NS.w, "w:pPr");
      let jc = childNS(pPr, NS.w, "jc");
      if (!jc) jc = insertBeforeFirst(pPr, doc.createElementNS(NS.w, "w:jc"), AFTER_JC);
      jc.setAttributeNS(NS.w, "w:val", "center");
      const tc = closestNS(p, NS.w, "tc");
      if (tc) {
        const tcPr = ensureFirstChild(tc, NS.w, "w:tcPr");
        let va = childNS(tcPr, NS.w, "vAlign");
        if (!va) va = insertBeforeFirst(tcPr, doc.createElementNS(NS.w, "w:vAlign"), AFTER_VALIGN);
        va.setAttributeNS(NS.w, "w:val", "center");
      }
      const wsp = closestNS(p, NS.wps, "wsp");
      const bodyPr = wsp && childNS(wsp, NS.wps, "bodyPr");
      if (bodyPr) bodyPr.setAttribute("anchor", "ctr");
      n++;
    }
    return n;
  }
  function centerPptx(doc) {
    let n = 0;
    for (const p of Array.from(doc.getElementsByTagNameNS(NS.a, "p"))) {
      if (!PLACEHOLDER_RE.test(ownTexts(p, NS.a).map((t) => t.textContent).join(""))) continue;
      ensureFirstChild(p, NS.a, "a:pPr").setAttribute("algn", "ctr");
      const sp = closestNS(p, NS.p, "sp");
      const txBody = sp && childNS(sp, NS.p, "txBody");
      const bodyPr = txBody && childNS(txBody, NS.a, "bodyPr");
      if (bodyPr) bodyPr.setAttribute("anchor", "ctr");
      const tc = closestNS(p, NS.a, "tc");
      if (tc) {
        let tcPr = childNS(tc, NS.a, "tcPr");
        if (!tcPr) {
          tcPr = doc.createElementNS(NS.a, "a:tcPr");
          const tb = childNS(tc, NS.a, "txBody");
          tc.insertBefore(tcPr, tb ? tb.nextSibling : tc.firstChild);
        }
        tcPr.setAttribute("anchor", "ctr");
      }
      n++;
    }
    return n;
  }
  function centerOfficePlaceholders(buffer, kind) {
    return editOfficeXml(buffer, kind, kind === "docx" ? centerDocx : centerPptx).buffer;
  }

  /** Replace characters [start, end) of a paragraph spread over several text runs. */
  function replaceAcrossRuns(texts, start, end, replacement, kind) {
    let pos = 0;
    let placed = false;
    for (const t of texts) {
      const s = t.textContent;
      const a = pos;
      const b = pos + s.length;
      pos = b;
      if (b <= start || a >= end) {
        if (!placed && a >= end) break;
        continue;
      }
      const from = Math.max(start, a) - a;
      const to = Math.min(end, b) - a;
      t.textContent = s.slice(0, from) + (placed ? "" : replacement) + s.slice(to);
      placed = true;
      if (kind === "docx") t.setAttributeNS(NS.xml, "xml:space", "preserve");
    }
  }

  /**
   * Turn every occurrence of `text` (as selected in the preview) into {{name}}.
   * Whitespace is matched loosely because the preview may render tabs/nbsp as spaces.
   */
  function officeMakePlaceholder(buffer, kind, text, name) {
    const wanted = String(text).replace(/\s+/g, " ").trim();
    const label = String(name).replace(/\s+/g, " ").trim();
    if (!wanted) throw userError(["Select some text on the certificate first."]);
    if (!label || /[{}]/.test(label)) throw userError(["Give the placeholder a name without { or } in it, e.g. Name."]);
    if (PLACEHOLDER_RE.test(wanted) || /[{}]/.test(wanted)) throw userError(["The selection already contains a placeholder. Select plain text only."]);
    const ns = kind === "docx" ? NS.w : NS.a;
    const pattern = new RegExp(wanted.split(" ").map((w) => w.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")).join("[\\s\\u00a0]+"), "g");
    const res = editOfficeXml(buffer, kind, (doc) => {
      let n = 0;
      for (const p of Array.from(doc.getElementsByTagNameNS(ns, "p"))) {
        const texts = ownTexts(p, ns);
        if (!texts.length) continue;
        // Work from the last match backwards so earlier offsets stay valid.
        const full = texts.map((t) => t.textContent).join("");
        const matches = Array.from(full.matchAll(pattern));
        for (let i = matches.length - 1; i >= 0; i--) {
          replaceAcrossRuns(texts, matches[i].index, matches[i].index + matches[i][0].length, `{{${label}}}`, kind);
          n++;
        }
      }
      return n;
    });
    if (!res.changed) {
      throw userError([`“${wanted}” wasn’t found as one piece of text in the template. Select text within a single line or paragraph.`]);
    }
    return { buffer: centerOfficePlaceholders(res.buffer, kind), count: res.changed };
  }

  /* ---------------- Fillable PDF ---------------- */

  async function inspectPdf(buffer) {
    let pdf;
    try {
      pdf = await PDFLib.PDFDocument.load(buffer);
    } catch (e) {
      throw userError([
        e && /encrypt/i.test(e.message)
          ? "This PDF is password-protected. Remove the protection and upload it again."
          : "This file is not a valid PDF.",
      ]);
    }
    const fields = pdf.getForm().getFields().filter((f) => f instanceof PDFLib.PDFTextField);
    return uniqueByNorm(fields.map((f) => f.getName()));
  }

  /**
   * Pick the closest of the 14 standard PDF fonts for a field, from the font named in its
   * default appearance (e.g. "/TiBo 24 Tf" or "/TimesNewRomanPS-BoldMT 18 Tf").
   * Without this, pdf-lib would draw every field in Helvetica.
   */
  function standardFontFor(field) {
    let da = "";
    try {
      da = String(field.acroField.getDefaultAppearance() || "");
    } catch (e) {
      /* no DA */
    }
    const m = /\/([^\s/]+)\s+[\d.]+\s+Tf/.exec(da);
    const name = (m ? m[1] : "").toLowerCase();
    const S = PDFLib.StandardFonts;
    const short = { helv: S.Helvetica, hebo: S.HelveticaBold, heit: S.HelveticaOblique, tiro: S.TimesRoman, tibo: S.TimesRomanBold, tiit: S.TimesRomanItalic, tibi: S.TimesRomanBoldItalic, cour: S.Courier, cobo: S.CourierBold, coit: S.CourierOblique };
    if (short[name]) return short[name];
    const bold = /bold|bd\b|black|heavy|semibold|demi/.test(name);
    const italic = /italic|oblique|\bit\b|-it/.test(name);
    if (/times|roman|serif|georgia|garamond|cambria|book|caslon|minion|baskerville/.test(name) && !/sans/.test(name)) {
      return bold && italic ? S.TimesRomanBoldItalic : bold ? S.TimesRomanBold : italic ? S.TimesRomanItalic : S.TimesRoman;
    }
    if (/cour|mono|consol/.test(name)) return bold ? S.CourierBold : italic ? S.CourierOblique : S.Courier;
    return bold && italic ? S.HelveticaBoldOblique : bold ? S.HelveticaBold : italic ? S.HelveticaOblique : S.Helvetica;
  }

  async function renderPdf(buffer, data, opts) {
    const pdf = await PDFLib.PDFDocument.load(buffer);
    let customFont = null;
    if (opts.fontBytes) {
      pdf.registerFontkit(root.fontkit);
      customFont = await pdf.embedFont(opts.fontBytes, { subset: true });
    }
    const standard = new Map();
    const form = pdf.getForm();
    for (const field of form.getFields()) {
      if (!(field instanceof PDFLib.PDFTextField)) continue;
      const value = data[norm(field.getName())];
      if (value === undefined) continue;
      const text = String(value);
      field.setText(text);
      let font = customFont;
      if (!font) {
        const fontName = standardFontFor(field);
        if (!standard.has(fontName)) standard.set(fontName, await pdf.embedFont(fontName));
        font = standard.get(fontName);
      }
      // Values are always centred in their field; long ones shrink to fit instead of being clipped.
      field.setAlignment(PDFLib.TextAlignment.Center);
      if (!field.isMultiline()) shrinkToFit(field, font, text);
      field.updateAppearances(font); // also marks the field clean, so pdf-lib won't redraw it in Helvetica
    }
    if (!opts.flatten) return pdf.save();
    form.flatten({ updateFieldAppearances: false });
    pruneDeadAnnots(pdf);
    return pdf.save();
  }

  function daFontSize(field) {
    const m = /\/[^\s/]+\s+([\d.]+)\s+Tf/.exec(String(field.acroField.getDefaultAppearance() || ""));
    return m ? Number(m[1]) : 0;
  }

  function shrinkToFit(field, font, text) {
    const size = daFontSize(field);
    const widget = field.acroField.getWidgets()[0];
    if (!size || !widget || !text) return; // size 0 = auto-size, which already fits
    const room = widget.getRectangle().width - 6;
    const width = font.widthOfTextAtSize(text, size);
    if (width > room && room > 0) field.setFontSize(Math.max(4, Math.floor(((size * room) / width) * 10) / 10));
  }

  /**
   * pdf-lib's flatten/removeField delete widget objects but can leave them listed in each
   * page's /Annots, which viewers (Acrobat, Poppler) then report as a damaged file.
   */
  function pruneDeadAnnots(pdf) {
    for (const page of pdf.getPages()) {
      const annots = page.node.Annots();
      if (!annots) continue;
      for (let i = annots.size() - 1; i >= 0; i--) {
        const ref = annots.get(i);
        if (ref instanceof PDFLib.PDFRef && !pdf.context.lookup(ref)) annots.remove(i);
      }
      if (annots.size() === 0) page.node.delete(PDFLib.PDFName.of("Annots"));
    }
  }

  /* ---------------- PDF field editing (placed with the mouse) ---------------- */

  // Font choices offered in the field editor → [DA short name, standard font]
  const FIELD_FONTS = {
    serif: ["TiRo", "Times-Roman"],
    "serif-bold": ["TiBo", "Times-Bold"],
    "serif-italic": ["TiIt", "Times-Italic"],
    sans: ["Helv", "Helvetica"],
    "sans-bold": ["HeBo", "Helvetica-Bold"],
  };
  function fontKeyFor(stdName) {
    for (const [key, v] of Object.entries(FIELD_FONTS)) if (v[1] === stdName) return key;
    return /Times/.test(stdName) ? (/Bold/.test(stdName) ? "serif-bold" : "serif") : /Bold/.test(stdName) ? "sans-bold" : "sans";
  }
  function hexToRgb(hex) {
    const m = /^#?([0-9a-f]{6})$/i.exec(hex || "");
    const v = m ? parseInt(m[1], 16) : 0;
    return [(v >> 16) & 255, (v >> 8) & 255, v & 255].map((c) => Math.round((c / 255) * 1000) / 1000);
  }
  function rgbToHex(rgb) {
    return "#" + rgb.map((c) => Math.round(c * 255).toString(16).padStart(2, "0")).join("");
  }
  function daColor(da) {
    const m = /([\d.]+)\s+([\d.]+)\s+([\d.]+)\s+rg/.exec(da || "");
    if (m) return [Number(m[1]), Number(m[2]), Number(m[3])];
    const g = /([\d.]+)\s+g(\s|$)/.exec(da || "");
    return g ? [Number(g[1]), Number(g[1]), Number(g[1])] : [0, 0, 0];
  }

  async function loadPdf(buffer) {
    try {
      return await PDFLib.PDFDocument.load(buffer);
    } catch (e) {
      throw userError([
        e && /encrypt/i.test(e.message) ? "This PDF is password-protected. Remove the protection and upload it again." : "This file is not a valid PDF.",
      ]);
    }
  }

  /** Make the DA font name resolvable by PDF viewers that regenerate field appearances. */
  function registerDrFont(pdf, daName, font) {
    const { PDFName, PDFDict } = PDFLib;
    const acro = pdf.getForm().acroForm.dict;
    let dr = acro.lookup(PDFName.of("DR"));
    if (!(dr instanceof PDFDict)) {
      dr = pdf.context.obj({});
      acro.set(PDFName.of("DR"), dr);
    }
    let fonts = dr.lookup(PDFName.of("Font"));
    if (!(fonts instanceof PDFDict)) {
      fonts = pdf.context.obj({});
      dr.set(PDFName.of("Font"), fonts);
    }
    fonts.set(PDFName.of(daName), font.ref);
  }

  async function styleField(pdf, field, style) {
    const [daName, stdName] = FIELD_FONTS[style.fontKey] || FIELD_FONTS.serif;
    const font = await pdf.embedFont(stdName);
    registerDrFont(pdf, daName, font);
    const [r, g, b] = hexToRgb(style.color || "#000000");
    const size = Math.max(0, Number(style.fontSize) || 0);
    field.acroField.setDefaultAppearance(`/${daName} ${size} Tf ${r} ${g} ${b} rg`);
    field.setAlignment(PDFLib.TextAlignment.Center);
    field.updateAppearances(font);
  }

  /**
   * Apply one edit to a PDF template's fields. Coordinates are PDF points from the
   * bottom-left of the page's crop box (as returned by pdfFieldBoxes).
   * op: { type: "add", name, page, x, y, width, height, fontKey, fontSize, color }
   *     { type: "update", name, newName?, x?, y?, width?, height?, fontKey?, fontSize?, color? }
   *     { type: "remove", name }
   * Returns { buffer, name } — name is the field's final name.
   */
  async function pdfEditField(buffer, op) {
    const pdf = await loadPdf(buffer);
    const form = pdf.getForm();
    const pages = pdf.getPages();
    const exists = (n) => form.getFields().some((f) => norm(f.getName()) === norm(n));
    const cleanName = (n) => String(n || "").replace(/\s+/g, " ").replace(/[.{}]/g, "").trim();
    let finalName = op.name;

    if (op.type === "add") {
      let name = cleanName(op.name) || "Field";
      if (exists(name)) {
        let i = 2;
        while (exists(`${name} ${i}`)) i++;
        name = `${name} ${i}`;
      }
      const page = pages[op.page];
      const crop = page.getCropBox();
      const field = form.createTextField(name);
      const font = await pdf.embedFont(PDFLib.StandardFonts.Helvetica);
      field.addToPage(page, { x: crop.x + op.x, y: crop.y + op.y, width: op.width, height: op.height, font, borderWidth: 0, borderColor: undefined, backgroundColor: undefined });
      await styleField(pdf, field, op);
      finalName = name;
    } else if (op.type === "update") {
      const field = form.getTextField(op.name);
      const widget = field.acroField.getWidgets()[0];
      if (op.newName != null && norm(op.newName) !== norm(op.name)) {
        const name = cleanName(op.newName);
        if (!name) throw userError(["A field needs a name, e.g. Name."]);
        if (exists(name)) throw userError([`There’s already a field called “${name}”.`]);
        field.acroField.setPartialName(name);
        finalName = name;
      } else if (op.newName != null) {
        // Same name with different capitals/spaces
        field.acroField.setPartialName(cleanName(op.newName) || op.name);
        finalName = cleanName(op.newName) || op.name;
      }
      if (op.x != null && widget) {
        const pageIndex = pages.findIndex((pg) => (pg.node.Annots() || { asArray: () => [] }).asArray().some((r) => r === pdf.context.getObjectRef(widget.dict)));
        const crop = pages[Math.max(0, pageIndex)].getCropBox();
        widget.setRectangle({ x: crop.x + op.x, y: crop.y + op.y, width: op.width, height: op.height });
      }
      const da = String(field.acroField.getDefaultAppearance() || "");
      await styleField(pdf, field, {
        fontKey: op.fontKey || fontKeyFor(standardFontFor(field)),
        fontSize: op.fontSize != null ? op.fontSize : daFontSize(field),
        color: op.color || rgbToHex(daColor(da)),
      });
    } else if (op.type === "remove") {
      form.removeField(form.getField(op.name));
      pruneDeadAnnots(pdf);
    }
    return { buffer: (await pdf.save()).buffer, name: finalName };
  }

  async function imageToPdf(buffer, fileName) {
    const pdf = await PDFLib.PDFDocument.create();
    const bytes = new Uint8Array(buffer);
    let img;
    try {
      img = /\.png$/i.test(fileName) ? await pdf.embedPng(bytes) : await pdf.embedJpg(bytes);
    } catch (e) {
      throw userError(["This image couldn’t be read. Upload a .png or .jpg file."]);
    }
    // Size the page like A4 on its longer side, keeping the image's proportions.
    const k = 842 / Math.max(img.width, img.height);
    const w = Math.round(img.width * k);
    const h = Math.round(img.height * k);
    pdf.addPage([w, h]).drawImage(img, { x: 0, y: 0, width: w, height: h });
    pdf.setTitle(fileName.replace(/\.[^.]+$/, ""));
    return (await pdf.save()).buffer;
  }

  /* ---------------- Public API: templates ---------------- */

  /** Placeholders in a template that's already in its working form. May be empty. */
  async function inspectBuffer(kind, buffer) {
    return kind === "pdf" ? inspectPdf(buffer) : inspectOffice(buffer);
  }

  /**
   * Read an uploaded template and turn it into its working form:
   * images → one-page PDF; Word/PowerPoint → paragraphs with placeholders centred.
   * Returns { kind, buffer, placeholders, fromImage }.
   */
  async function prepareTemplate(fileName, buffer) {
    const kind = kindFromName(fileName);
    if (!kind) throw userError(["Upload a .docx, .pptx, .pdf, .png or .jpg template."]);
    const fromImage = IMAGE_EXT.test(fileName);
    let working = buffer;
    if (fromImage) working = await imageToPdf(buffer, fileName);
    if (kind !== "pdf") {
      inspectOffice(buffer); // fail early with a clear message on broken files/tags
      working = centerOfficePlaceholders(buffer, kind);
    }
    return { kind, buffer: working, placeholders: await inspectBuffer(kind, working), fromImage };
  }

  /** Back-compat for the smoke test: same as prepareTemplate but errors on zero placeholders. */
  async function inspectTemplate(fileName, buffer) {
    const t = await prepareTemplate(fileName, buffer);
    if (!t.placeholders.length) throw userError(["No placeholders found."]);
    return t;
  }

  /* ---------------- Excel ---------------- */

  function buildExcelTemplate(placeholders, templateName) {
    const wb = XLSX.utils.book_new();
    const data = XLSX.utils.aoa_to_sheet([placeholders]);
    data["!cols"] = placeholders.map((p) => ({ wch: Math.max(16, p.length + 4) }));
    data["!freeze"] = { xSplit: 0, ySplit: 1 };
    XLSX.utils.book_append_sheet(wb, data, "Data");

    const help = XLSX.utils.aoa_to_sheet([
      ["How to fill this sheet"],
      [""],
      [`Template: ${templateName}`],
      [""],
      ["1. Go to the Data sheet. Keep the first row (the column names) exactly as it is."],
      ["2. Add one row per certificate, starting from row 2."],
      ["3. Values appear on the certificate exactly as they show in Excel — type dates the way they should be printed, e.g. 1 December 2026."],
      ["4. Empty cells leave that part of the certificate blank."],
      ["5. Save the file and upload it back in step 2 of the portal."],
      [""],
      ["Columns in this template:"],
      ...placeholders.map((p) => [`• ${p}`]),
    ]);
    help["!cols"] = [{ wch: 110 }];
    XLSX.utils.book_append_sheet(wb, help, "Instructions");
    return XLSX.write(wb, { bookType: "xlsx", type: "array" });
  }

  function parseExcel(buffer, placeholders) {
    let wb;
    try {
      wb = XLSX.read(buffer, { type: "array" });
    } catch (e) {
      throw userError(["This file could not be read as a spreadsheet. Upload .xlsx, .xls or .csv."]);
    }
    const sheetName = wb.SheetNames.find((n) => norm(n) === "data") || wb.SheetNames[0];
    const ws = wb.Sheets[sheetName];
    // raw:false → use the text Excel displays (formatted dates, numbers, percentages).
    const grid = XLSX.utils.sheet_to_json(ws, { header: 1, raw: false, defval: "", blankrows: false });
    if (!grid.length) throw userError([`The sheet “${sheetName}” is empty.`]);

    const headers = grid[0].map((h) => String(h).replace(/\s+/g, " ").trim());
    const headerIndex = new Map();
    headers.forEach((h, i) => {
      if (h && !headerIndex.has(norm(h))) headerIndex.set(norm(h), i);
    });

    const matched = placeholders.filter((p) => headerIndex.has(norm(p)));
    const missing = placeholders.filter((p) => !headerIndex.has(norm(p)));
    const phKeys = new Set(placeholders.map(norm));
    const extra = headers.filter((h) => h && !phKeys.has(norm(h)));
    if (!matched.length) {
      throw userError([
        `None of the template’s placeholders (${placeholders.join(", ")}) appear in the first row of “${sheetName}”. Download the Excel template and fill that instead.`,
      ]);
    }

    const rows = [];
    for (let r = 1; r < grid.length; r++) {
      const line = grid[r];
      if (!line.some((v) => String(v).trim() !== "")) continue;
      const values = {};
      for (const p of placeholders) {
        const i = headerIndex.get(norm(p));
        values[p] = i === undefined ? "" : String(line[i] == null ? "" : line[i]).trim();
      }
      rows.push({ excelRow: r + 1, values });
    }
    if (!rows.length) throw userError([`“${sheetName}” has column names but no data rows yet.`]);

    const blanks = {};
    for (const p of matched) {
      const n = rows.filter((row) => row.values[p] === "").length;
      if (n) blanks[p] = n;
    }
    return { sheetName, rows, matched, missing, extra, blanks };
  }

  /* ---------------- File names ---------------- */

  function safeFileName(s) {
    return String(s)
      .replace(/[\\/:*?"<>|\u0000-\u001f]+/g, " ")
      .replace(/\s+/g, " ")
      .replace(/^[.\s]+|[.\s]+$/g, "")
      .slice(0, 120);
  }

  function makeNamer(column, total) {
    const used = new Map();
    const width = String(total).length;
    return function (row, index) {
      const serial = String(index + 1).padStart(width, "0");
      let base = column ? safeFileName(row.values[column] || "") : "";
      if (!base) base = `certificate-${serial}`;
      const key = base.toLowerCase();
      const n = (used.get(key) || 0) + 1;
      used.set(key, n);
      return n === 1 ? base : `${base} (${n})`;
    };
  }

  /* ---------------- Generation ---------------- */

  /**
   * opts: { kind, template (ArrayBuffer), templateName, rows, nameColumn,
   *         fontBytes?, flatten?, combined?, onProgress?(phase, done, total) }
   * returns { blob|uint8array, count, failures: [{excelRow, name, message}] }
   */
  async function generate(opts) {
    const { kind, template, rows } = opts;
    const progress = opts.onProgress || function () {};
    const zip = new JSZip();
    const nameFor = makeNamer(opts.nameColumn, rows.length);
    const failures = [];
    const combined = kind === "pdf" && opts.combined ? await PDFLib.PDFDocument.create() : null;
    let count = 0;
    let lastYield = Date.now();

    for (let i = 0; i < rows.length; i++) {
      const row = rows[i];
      const name = nameFor(row, i);
      const data = {};
      for (const k of Object.keys(row.values)) data[norm(k)] = row.values[k];
      try {
        let bytes;
        if (kind === "pdf") {
          bytes = await renderPdf(template, data, opts);
          if (combined) {
            // Copying unflattened pages would merge clashing form fields, so print copies are always flattened.
            const flat = opts.flatten ? bytes : await renderPdf(template, data, Object.assign({}, opts, { flatten: true }));
            const src = await PDFLib.PDFDocument.load(flat);
            const pages = await combined.copyPages(src, src.getPageIndices());
            pages.forEach((p) => combined.addPage(p));
          }
        } else {
          bytes = renderOffice(template, data);
        }
        zip.file(`${name}.${kind}`, bytes);
        count++;
      } catch (e) {
        failures.push({ excelRow: row.excelRow, name, message: describeRenderError(e, kind, opts) });
      }
      progress("render", i + 1, rows.length);
      if (Date.now() - lastYield > 40) {
        await new Promise((r) => setTimeout(r, 0)); // let the progress bar repaint
        lastYield = Date.now();
      }
    }

    if (combined && combined.getPageCount()) {
      zip.file("_all-certificates-combined.pdf", await combined.save());
    }
    if (failures.length) {
      zip.file(
        "_errors.txt",
        failures.map((f) => `Excel row ${f.excelRow} (${f.name}): ${f.message}`).join("\r\n") + "\r\n"
      );
    }

    const type = opts.output === "uint8array" ? "uint8array" : "blob";
    const out = await zip.generateAsync({ type, compression: "DEFLATE", compressionOptions: { level: 6 } }, (m) =>
      progress("zip", Math.round(m.percent), 100)
    );
    return { zip: out, count, failures };
  }

  function describeRenderError(e, kind, opts) {
    const msg = (e && e.message) || String(e);
    if (kind === "pdf" && /WinAnsi cannot encode/i.test(msg)) {
      return opts.fontBytes
        ? "The uploaded font does not contain some characters in this row."
        : "This row has characters the built-in PDF font can’t show (e.g. accents or non-Latin script). Upload a .ttf/.otf font that supports them (step I, under the placeholders).";
    }
    if (e && e.properties && e.properties.errors) return explainDocxError(e).join(" ");
    return msg;
  }

  /* ---------------- Preview / pilot helpers ---------------- */

  /** Fill the template with one set of values ({placeholder: value}); returns the file bytes. */
  async function renderSingle(opts) {
    const data = {};
    for (const k of Object.keys(opts.values || {})) data[norm(k)] = opts.values[k];
    return opts.kind === "pdf" ? renderPdf(opts.template, data, opts) : renderOffice(opts.template, data);
  }

  function formatDate(d) {
    return d.toLocaleDateString("en-GB", { day: "numeric", month: "long", year: "numeric" });
  }

  /** A plausible pilot value for a placeholder, guessed from its name. */
  function exampleValue(placeholder) {
    const k = norm(placeholder);
    const today = new Date();
    const has = (re) => re.test(k);
    if (has(/e-?mail/)) return "asha.rao@example.com";
    if (has(/start|from|commence/) && has(/date|on|from/)) return formatDate(new Date(today.getFullYear(), today.getMonth() - 1, 1));
    if (has(/end|to|till|until|complet/) && has(/date|on|to|till|until/)) return formatDate(new Date(today.getFullYear(), today.getMonth(), 0));
    if (has(/date|dated|issued? on|day/)) return formatDate(today);
    if (has(/\b(no|number|num|id|serial|ref|reference|code)\b|#/)) return `CERT-${today.getFullYear()}-0001`;
    if (has(/institut|college|school|univ|organi[sz]|company|academy|centre|center/)) return "Example Institute of Technology";
    if (has(/dept|department|faculty|division/)) return "Department of Computer Science";
    if (has(/course|program|training|workshop|event|seminar|conference|subject|title of/)) return "Data Analytics Workshop";
    if (has(/grade/)) return "A";
    if (has(/score|marks|percent|cgpa|gpa/)) return "92";
    if (has(/rank|position|place|prize|award|achievement/)) return "First Prize";
    if (has(/duration|hours|period/)) return "40 hours";
    if (has(/city|venue|location|place/)) return "Mumbai";
    if (has(/designation|role|title/)) return "Research Scholar";
    if (has(/father|mother|parent|guardian/)) return "Ramesh Rao";
    if (has(/name|participant|student|recipient|candidate|awardee/)) return "Asha Rao";
    return `Sample ${placeholder}`;
  }

  /**
   * Where each fillable PDF field sits, in PDF points relative to its page's crop box,
   * so the preview can outline the fields on the blank template.
   */
  async function pdfFieldBoxes(buffer) {
    const pdf = await loadPdf(buffer);
    const pages = pdf.getPages();
    const pageOfRef = new Map();
    pages.forEach((page, i) => {
      const annots = page.node.Annots();
      if (!annots) return;
      for (let j = 0; j < annots.size(); j++) {
        const ref = annots.get(j);
        if (ref instanceof PDFLib.PDFRef) pageOfRef.set(ref.toString(), i);
      }
    });
    const boxes = [];
    for (const field of pdf.getForm().getFields()) {
      if (!(field instanceof PDFLib.PDFTextField)) continue;
      for (const widget of field.acroField.getWidgets()) {
        const ref = pdf.context.getObjectRef(widget.dict);
        const pageIndex = ref ? pageOfRef.get(ref.toString()) : undefined;
        if (pageIndex === undefined) continue;
        const crop = pages[pageIndex].getCropBox();
        const r = widget.getRectangle();
        const da = String(field.acroField.getDefaultAppearance() || "");
        boxes.push({
          name: field.getName(), page: pageIndex, x: r.x - crop.x, y: r.y - crop.y, width: r.width, height: r.height,
          pageWidth: crop.width, pageHeight: crop.height,
          fontKey: fontKeyFor(standardFontFor(field)), fontSize: daFontSize(field), color: rgbToHex(daColor(da)),
        });
      }
    }
    return boxes;
  }

  function userError(messages) {
    const e = new Error(messages.join(" "));
    e.userMessages = messages;
    return e;
  }

  root.CertifyCore = {
    norm,
    kindFromName,
    inspectTemplate,
    prepareTemplate,
    inspectBuffer,
    officeMakePlaceholder,
    pdfEditField,
    pageSizes: async (buffer) => (await loadPdf(buffer)).getPages().map((pg) => { const c = pg.getCropBox(); return { width: c.width, height: c.height }; }),
    buildExcelTemplate,
    parseExcel,
    generate,
    renderSingle,
    describeError: describeRenderError,
    exampleValue,
    pdfFieldBoxes,
    safeFileName,
  };
})(typeof window !== "undefined" ? window : globalThis);
