// Smoke test for public/assets/core.js using the same vendored browser bundles the site loads.
// Run with: npm test  (writes outputs to $TEST_OUT or ./test-output)
const fs = require("fs");
const path = require("path");
const vm = require("vm");
const assert = require("assert");

const ROOT = path.join(__dirname, "..", "public");
const OUT = process.env.TEST_OUT || path.join(__dirname, "..", "test-output");
fs.mkdirSync(OUT, { recursive: true });

const { DOMParser, XMLSerializer } = require("@xmldom/xmldom");
const ctx = { console, setTimeout, clearTimeout, setImmediate, TextEncoder, TextDecoder, Uint8Array, ArrayBuffer, Promise, DOMParser, XMLSerializer };
ctx.window = ctx; ctx.self = ctx; ctx.globalThis = ctx;
vm.createContext(ctx);
for (const f of ["docxtemplater.bundle.js", "xlsx.full.min.js", "jszip.min.js", "pdf-lib.min.js", "fontkit.umd.min.js"]) {
  vm.runInContext(fs.readFileSync(path.join(ROOT, "vendor", f), "utf8"), ctx, { filename: f });
}
vm.runInContext(fs.readFileSync(path.join(ROOT, "assets", "core.js"), "utf8"), ctx, { filename: "core.js" });
const C = ctx.CertifyCore;
const buf = (p) => { const b = fs.readFileSync(p); return b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength); };

async function run(sample, rowsFor, extra = {}) {
  const tpl = buf(path.join(ROOT, "samples", sample));
  const { kind, placeholders } = await C.inspectTemplate(sample, tpl);
  console.log(`\n${sample}: kind=${kind} placeholders=${JSON.stringify(placeholders)}`);

  // Excel template round trip: build it, fill rows in with SheetJS, parse it back.
  const xlsxTpl = C.buildExcelTemplate(placeholders, sample);
  const wb = ctx.XLSX.read(xlsxTpl, { type: "array" });
  assert.strictEqual(wb.SheetNames.join(","), "Data,Instructions");
  const ws = wb.Sheets.Data;
  ctx.XLSX.utils.sheet_add_aoa(ws, rowsFor(placeholders), { origin: "A2" });
  const filled = ctx.XLSX.write(wb, { bookType: "xlsx", type: "array" });
  fs.writeFileSync(path.join(OUT, sample + (extra.tag || "") + ".data.xlsx"), Buffer.from(filled));
  const parsed = C.parseExcel(filled, placeholders);
  console.log(`  rows=${parsed.rows.length} missing=${parsed.missing} blanks=${JSON.stringify(parsed.blanks)}`);

  let lastPhase = "";
  const res = await C.generate({
    kind, template: tpl, templateName: sample, rows: parsed.rows, nameColumn: placeholders.find((p) => /name/i.test(p)),
    output: "uint8array", flatten: true, combined: true, onProgress: (ph) => (lastPhase = ph), ...extra,
  });
  const zipPath = path.join(OUT, sample + (extra.tag || "") + ".certificates.zip");
  fs.writeFileSync(zipPath, Buffer.from(res.zip));
  const z = await ctx.JSZip.loadAsync(res.zip);
  const names = Object.keys(z.files);
  console.log(`  generated=${res.count} failures=${JSON.stringify(res.failures)} zip=${names.join(" | ")}`);
  assert.strictEqual(lastPhase, "zip");
  return { kind, z, names, res };
}

(async () => {
  // DOCX: includes a duplicate name and an empty name to exercise file naming.
  const d = await run("sample-certificate.docx", (ph) => [
    ph.map((p) => (p === "Name" ? "Asha Rao" : `${p} A & <b>`)),
    ph.map((p) => (p === "Name" ? "Asha Rao" : `${p} B`)),
    ph.map((p) => (p === "Name" ? "" : `${p} C`)),
  ]);
  assert.strictEqual(d.res.count, 3);
  assert.ok(d.names.includes("Asha Rao.docx") && d.names.includes("Asha Rao (2).docx") && d.names.includes("certificate-3.docx"));
  const xml = await d.z.file("Asha Rao.docx").async("uint8array").then((b) => ctx.JSZip.loadAsync(b)).then((zz) => zz.file("word/document.xml").async("string"));
  assert.ok(!xml.includes("{{"), "docx still has placeholders");
  assert.ok(xml.includes("Asha Rao") && xml.includes("Course A &amp; &lt;b&gt;"), "docx values not escaped/rendered");

  const p = await run("sample-certificate.pptx", (ph) => [ph.map((x) => `${x} ✓ one`), ph.map((x) => `${x} two`)]);
  assert.strictEqual(p.res.count, 2);
  const slide = await p.z.file(p.names.find((n) => n.endsWith(".pptx"))).async("uint8array").then((b) => ctx.JSZip.loadAsync(b)).then((zz) => zz.file("ppt/slides/slide1.xml").async("string"));
  assert.ok(!slide.includes("{{") && slide.includes("Event ✓ one"), "pptx not rendered");

  // PDF without custom font: a non-Latin name must fail that row only, with a helpful message.
  const f = await run("sample-certificate-fillable.pdf", (ph) => [ph.map((x) => `${x} 1`), ph.map((x) => (x === "Name" ? "राहुल" : `${x} 2`)), ph.map((x) => `${x} 3`)]);
  assert.strictEqual(f.res.count, 2);
  assert.strictEqual(f.res.failures.length, 1);
  assert.ok(f.names.includes("_all-certificates-combined.pdf") && f.names.includes("_errors.txt"));
  const combined = await ctx.PDFLib.PDFDocument.load(await f.z.file("_all-certificates-combined.pdf").async("uint8array"));
  assert.strictEqual(combined.getPageCount(), 2);

  // PDF with an uploaded Unicode font renders names the standard fonts can't (Ł is outside WinAnsi).
  const fontPath = ["/usr/share/fonts/truetype/dejavu/DejaVuSerif.ttf", "/usr/share/fonts/truetype/liberation/LiberationSerif-Regular.ttf"].find(fs.existsSync);
  if (fontPath) {
    const g = await run("sample-certificate-fillable.pdf", (ph) => [ph.map((x) => (x === "Name" ? "Łucja Żółć" : `${x} 2`))], { tag: ".custom-font", fontBytes: new Uint8Array(fs.readFileSync(fontPath)) });
    assert.strictEqual(g.res.failures.length, 0, "custom font row failed");
    console.log("  custom font OK:", fontPath);
  } else console.log("  (no Unicode TTF on this machine; skipped custom-font test)");

  // Centring: every paragraph holding a placeholder is centred in Word and PowerPoint output.
  const docXml = await d.z.file("Asha Rao.docx").async("uint8array").then((b) => ctx.JSZip.loadAsync(b)).then((zz) => zz.file("word/document.xml").async("string"));
  const paras = docXml.split("</w:p>").filter((x) => x.includes("Asha Rao") || x.includes("Course A"));
  assert.ok(paras.length && paras.every((x) => /<w:jc w:val="center"\/>/.test(x)), "docx placeholder paragraphs not centred");
  assert.ok(/^<\?xml/.test(docXml), "docx lost its XML declaration");
  assert.ok(/algn="ctr"/.test(slide) && /anchor="ctr"/.test(slide), "pptx placeholders not centred");

  // Selecting text in a template and making it a placeholder (run-aware, all occurrences).
  const docxTpl = buf(path.join(ROOT, "samples", "sample-certificate.docx"));
  const made = C.officeMakePlaceholder(docxTpl, "docx", "Certificate  of Completion", "Title");
  assert.strictEqual(made.count, 1);
  assert.ok((await C.inspectBuffer("docx", made.buffer)).includes("Title"));
  const pptTpl = buf(path.join(ROOT, "samples", "sample-certificate.pptx"));
  const madeP = C.officeMakePlaceholder(pptTpl, "pptx", "This is to certify that", "Lead in");
  assert.ok((await C.inspectBuffer("pptx", madeP.buffer)).includes("Lead in"));
  const missing = (() => { try { C.officeMakePlaceholder(docxTpl, "docx", "not in the doc", "X"); } catch (e) { return e.userMessages[0]; } })();
  assert.ok(/wasn’t found/.test(missing));

  // Image template → PDF → fields placed with the mouse → generate (centred, shrunk to fit).
  const png = Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAIAAAABCAIAAAB7QOjdAAAAEUlEQVR4nGP4z8DAwMDAwAAAHvMC/sBdn+UAAAAASUVORK5CYII=", "base64");
  const img = await C.prepareTemplate("plain.png", png.buffer.slice(png.byteOffset, png.byteOffset + png.byteLength));
  assert.strictEqual(img.kind, "pdf"); assert.strictEqual(img.placeholders.length, 0); assert.ok(img.fromImage);
  let r1 = await C.pdfEditField(img.buffer, { type: "add", name: "Name", page: 0, x: 100, y: 200, width: 300, height: 40, fontKey: "serif-bold", fontSize: 28, color: "#1c2b4a" });
  let r2 = await C.pdfEditField(r1.buffer, { type: "add", name: "Name", page: 0, x: 100, y: 100, width: 120, height: 20, fontKey: "sans", fontSize: 14 });
  assert.strictEqual(r2.name, "Name 2", "duplicate names should get a number");
  let r3 = await C.pdfEditField(r2.buffer, { type: "update", name: "Name 2", newName: "Course", x: 110, y: 90, width: 150, height: 24, fontSize: 16 });
  const boxes = await C.pdfFieldBoxes(r3.buffer);
  const course = boxes.find((b) => b.name === "Course");
  assert.ok(course && Math.abs(course.x - 110) < 0.01 && course.fontSize === 16 && course.fontKey === "sans");
  assert.strictEqual(boxes.find((b) => b.name === "Name").fontKey, "serif-bold");
  const r4 = await C.pdfEditField(r3.buffer, { type: "add", name: "Temp", page: 0, x: 10, y: 10, width: 50, height: 20 });
  const r5 = await C.pdfEditField(r4.buffer, { type: "remove", name: "Temp" });
  assert.deepStrictEqual(Array.from(await C.inspectBuffer("pdf", r5.buffer)), ["Name", "Course"]);
  const filled = await C.renderSingle({ kind: "pdf", template: r5.buffer, values: { Name: "A very long participant name that will not fit", Course: "X" }, flatten: false });
  const fd = await ctx.PDFLib.PDFDocument.load(filled);
  const nameField = fd.getForm().getTextField("Name");
  assert.strictEqual(nameField.getAlignment(), ctx.PDFLib.TextAlignment.Center, "pdf value not centred");
  assert.ok(Number(/\/(?:TiBo|Times-Bold)\S* ([\d.]+) Tf/.exec(nameField.acroField.getDefaultAppearance())[1]) < 28, "long value not shrunk");
  fs.writeFileSync(path.join(OUT, "placed-fields.pdf"), await C.renderSingle({ kind: "pdf", template: r5.buffer, values: { Name: "Asha Rao", Course: "Data Analytics" }, flatten: true }));
  console.log("\ncentring, make-placeholder, image template and field editing: OK");

  // Bad template errors
  const bad = await C.inspectTemplate("x.docx", new Uint8Array([1, 2, 3]).buffer).catch((e) => e.userMessages);
  console.log("\nbad file →", bad);
  console.log("\nAll checks passed. Outputs in", OUT);
})().catch((e) => { console.error("FAILED:", e); process.exit(1); });
