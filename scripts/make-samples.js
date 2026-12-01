// Builds the sample templates offered on the site: public/samples/*.{docx,pptx,pdf}
// Run with: npm run samples
const fs = require("fs");
const path = require("path");
const docx = require("docx");
const PptxGenJS = require("pptxgenjs");
const { PDFDocument, StandardFonts, rgb, TextAlignment } = require("pdf-lib");

const OUT = path.join(__dirname, "..", "public", "samples");
fs.mkdirSync(OUT, { recursive: true });

const INK = "1C2B4A";

async function makeDocx() {
  const { Document, Packer, Paragraph, TextRun, AlignmentType, PageOrientation, BorderStyle } = docx;
  const p = (text, opts = {}) =>
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: opts.after ?? 200 },
      children: [new TextRun({ text, font: opts.font || "Georgia", size: opts.size || 26, bold: opts.bold, italics: opts.italics, color: opts.color || INK })],
    });
  const doc = new Document({
    sections: [
      {
        properties: {
          page: {
            size: { orientation: PageOrientation.LANDSCAPE, width: 11906, height: 16838 }, // docx swaps these for landscape
            margin: { top: 1100, bottom: 900, left: 1200, right: 1200 },
            borders: {
              pageBorders: { display: "allPages", offsetFrom: "page" },
              pageBorderTop: { style: BorderStyle.DOUBLE, size: 18, color: INK, space: 24 },
              pageBorderBottom: { style: BorderStyle.DOUBLE, size: 18, color: INK, space: 24 },
              pageBorderLeft: { style: BorderStyle.DOUBLE, size: 18, color: INK, space: 24 },
              pageBorderRight: { style: BorderStyle.DOUBLE, size: 18, color: INK, space: 24 },
            },
          },
        },
        children: [
          p("{{Organisation}}", { size: 28, after: 500 }),
          p("Certificate of Completion", { size: 64, bold: true, after: 400 }),
          p("This is to certify that", { italics: true, after: 200 }),
          p("{{Name}}", { size: 56, bold: true, after: 300 }),
          p("has successfully completed the course", { italics: true, after: 200 }),
          p("{{Course}}", { size: 36, bold: true, after: 200 }),
          p("held from {{Start Date}} to {{End Date}}, with grade {{Grade}}.", { after: 900 }),
          new Paragraph({
            alignment: AlignmentType.CENTER,
            children: [
              new TextRun({ text: "Certificate no. {{Certificate No}}", font: "Georgia", size: 20, color: INK }),
              new TextRun({ text: "\t\t\t\t\t\t" }),
              new TextRun({ text: "Issued on {{Issue Date}}", font: "Georgia", size: 20, color: INK }),
            ],
          }),
        ],
      },
    ],
  });
  fs.writeFileSync(path.join(OUT, "sample-certificate.docx"), await Packer.toBuffer(doc));
}

async function makePptx() {
  const pptx = new PptxGenJS();
  pptx.layout = "LAYOUT_WIDE"; // 13.33 x 7.5 in
  const s = pptx.addSlide();
  s.background = { color: "FFFFFF" };
  s.addShape(pptx.ShapeType.rect, { x: 0.3, y: 0.3, w: 12.73, h: 6.9, line: { color: INK, width: 3 }, fill: { type: "none" } });
  s.addShape(pptx.ShapeType.rect, { x: 0.45, y: 0.45, w: 12.43, h: 6.6, line: { color: INK, width: 0.75 }, fill: { type: "none" } });
  const t = (text, y, h, size, opts = {}) =>
    s.addText(text, { x: 0.8, y, w: 11.73, h, align: "center", fontFace: "Georgia", fontSize: size, color: INK, ...opts });
  t("{{Organisation}}", 0.8, 0.5, 16);
  t("Certificate of Participation", 1.4, 0.9, 40, { bold: true });
  t("This is to certify that", 2.45, 0.5, 16, { italic: true });
  t("{{Name}}", 3.0, 0.9, 36, { bold: true });
  t("participated in {{Event}} held on {{Date}}.", 4.0, 0.6, 18);
  t("Certificate no. {{Certificate No}}", 6.1, 0.4, 11, { x: 0.8, w: 5, align: "left" });
  t("Issued on {{Issue Date}}", 6.1, 0.4, 11, { x: 7.53, w: 5, align: "right" });
  await pptx.writeFile({ fileName: path.join(OUT, "sample-certificate.pptx") });
}

async function makePdf() {
  const pdf = await PDFDocument.create();
  const page = pdf.addPage([842, 595]); // A4 landscape
  const serif = await pdf.embedFont(StandardFonts.TimesRoman);
  const serifBold = await pdf.embedFont(StandardFonts.TimesRomanBold);
  const serifItalic = await pdf.embedFont(StandardFonts.TimesRomanItalic);
  const ink = rgb(0x1c / 255, 0x2b / 255, 0x4a / 255);
  const W = 842;
  page.drawRectangle({ x: 22, y: 22, width: W - 44, height: 551, borderColor: ink, borderWidth: 3 });
  page.drawRectangle({ x: 32, y: 32, width: W - 64, height: 531, borderColor: ink, borderWidth: 0.75 });
  const center = (text, y, font, size) =>
    page.drawText(text, { x: (W - font.widthOfTextAtSize(text, size)) / 2, y, font, size, color: ink });
  center("Certificate of Achievement", 440, serifBold, 38);
  center("This is to certify that", 380, serifItalic, 16);
  center("has been awarded this certificate for", 270, serifItalic, 16);

  const form = pdf.getForm();
  // daFont: standard-font short name kept in the field's default appearance, so the portal
  // (and PDF viewers) fill it in Times rather than Helvetica.
  const field = (name, x, y, w, h, size, font, daFont) => {
    const f = form.createTextField(name);
    f.setAlignment(TextAlignment.Center);
    f.addToPage(page, { x, y, width: w, height: h, font, borderWidth: 0, borderColor: undefined, backgroundColor: undefined, textColor: ink });
    f.acroField.setDefaultAppearance(`/${daFont} ${size} Tf 0.11 0.169 0.29 rg`);
    f.updateAppearances(font);
    return f;
  };
  field("Name", 121, 310, 600, 50, 32, serifBold, "TiBo");
  field("Achievement", 121, 215, 600, 36, 20, serif, "TiRo");
  field("Date", 121, 90, 260, 24, 12, serif, "TiRo");
  field("Certificate No", 461, 90, 260, 24, 12, serif, "TiRo");
  page.drawLine({ start: { x: 151, y: 86 }, end: { x: 351, y: 86 }, thickness: 0.5, color: ink });
  page.drawLine({ start: { x: 491, y: 86 }, end: { x: 691, y: 86 }, thickness: 0.5, color: ink });
  page.drawText("Date", { x: 240, y: 72, size: 9, font: serif, color: ink });
  page.drawText("Certificate no.", { x: 563, y: 72, size: 9, font: serif, color: ink });
  fs.writeFileSync(path.join(OUT, "sample-certificate-fillable.pdf"), await pdf.save());
}

(async () => {
  await makeDocx();
  await makePptx();
  await makePdf();
  console.log("Samples written to", OUT, fs.readdirSync(OUT));
})().catch((e) => {
  console.error(e);
  process.exit(1);
});
