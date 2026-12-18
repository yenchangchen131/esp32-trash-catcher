// 把純 LLM 版報告的 markdown 轉成 Word：report/finalReport_trashCan_LLM.md -> .docx
//
// 需要 npm 套件 docx、sharp（SVG 圖轉 PNG）。在任一個資料夾 `npm install docx sharp`，再
//   NODE_PATH=<那個資料夾>/node_modules node tools/build_llm_report.js
// 只認得這份報告用到的 markdown：# 標題、## / ### 章節、段落（**粗體**、`程式`、[連結](網址)、
// <網址>）、- 和 1. 清單、表格、```程式區塊```、![](圖)。「表 N　」開頭的行當表名，「圖 N　」
// 開頭的行當圖說。圖的路徑後面加 #w=300 可以指定寬度（px，600 約等於版心寬）。
const fs = require("fs");
const path = require("path");
const sharp = require("sharp");
const {
  Document, Packer, Paragraph, TextRun, ExternalHyperlink, Table, TableRow, TableCell, ImageRun,
  HeadingLevel, AlignmentType, WidthType, BorderStyle, ShadingType, LevelFormat, PageBreak,
  TableOfContents, Footer, PageNumber,
} = require("docx");

const ROOT = path.join(__dirname, "..");
const SRC = path.join(ROOT, "report", "finalReport_trashCan_LLM.md");
const OUT = process.argv[2] || path.join(ROOT, "report", "finalReport_trashCan_LLM.docx");

const LATIN = "Times New Roman", CJK = "BiauKaiTC Regular", MONO = "Menlo";
const FONT = { ascii: LATIN, hAnsi: LATIN, cs: LATIN, eastAsia: CJK };
const MONO_FONT = { ascii: MONO, hAnsi: MONO, cs: MONO, eastAsia: CJK };
const BODY = 24;            // 12 pt
const PAGE_W = 11906, MARGIN = 1300, TEXT_W = PAGE_W - 2 * MARGIN;   // A4, DXA
const HEAD_FILL = "E8EEF4", CODE_FILL = "F4F5F7", BORDER = "9AA5B1";

// ---------- inline: **bold**, `code`, [text](url), <url> ----------
function inline(text, opts = {}) {
  const out = [];
  const re = /\*\*(.+?)\*\*|`([^`]+)`|\[([^\]]+)\]\(([^)]+)\)|<(https?:[^>]+)>/g;
  let last = 0, m;
  const run = (t, extra = {}) => new TextRun({ text: t, font: FONT, size: opts.size || BODY,
                                               bold: opts.bold, ...extra });
  while ((m = re.exec(text))) {
    if (m.index > last) out.push(run(text.slice(last, m.index)));
    if (m[1]) out.push(run(m[1], { bold: true }));
    else if (m[2]) out.push(new TextRun({ text: m[2], font: MONO_FONT, size: (opts.size || BODY) - 4 }));
    else if (m[3]) out.push(new ExternalHyperlink({ link: m[4],
      children: [run(m[3], { style: "Hyperlink" })] }));
    else if (m[5]) out.push(new ExternalHyperlink({ link: m[5],
      children: [run(m[5], { style: "Hyperlink" })] }));
    last = re.lastIndex;
  }
  if (last < text.length) out.push(run(text.slice(last)));
  return out;
}

const para = (text, o = {}) => new Paragraph({
  children: inline(text, o),
  alignment: o.align,
  spacing: { before: o.before ?? 0, after: o.after ?? 120, line: 360 },
  keepNext: o.keepNext,
});

// ---------- tables ----------
const cellBorder = { style: BorderStyle.SINGLE, size: 4, color: BORDER };
function table(rows) {
  const n = rows[0].length;
  // column widths from the longest text in each column (CJK counts double), clamped
  const len = s => [...s.replace(/\*\*|`/g, "")].reduce((a, c) => a + (c.charCodeAt(0) > 0x2e80 ? 2 : 1), 0);
  const want = [...Array(n)].map((_, j) => Math.min(50, Math.max(9, ...rows.map(r => len(r[j] || "")))));
  const sum = want.reduce((a, b) => a + b, 0);
  const widths = want.map(w => Math.floor(TEXT_W * w / sum));
  widths[n - 1] += TEXT_W - widths.reduce((a, b) => a + b, 0);
  return new Table({
    width: { size: TEXT_W, type: WidthType.DXA },
    columnWidths: widths,
    rows: rows.map((r, i) => new TableRow({
      tableHeader: i === 0,
      cantSplit: true,
      children: r.map((c, j) => new TableCell({
        width: { size: widths[j], type: WidthType.DXA },
        borders: { top: cellBorder, bottom: cellBorder, left: cellBorder, right: cellBorder },
        shading: i === 0 ? { type: ShadingType.CLEAR, fill: HEAD_FILL, color: "auto" } : undefined,
        margins: { top: 40, bottom: 40, left: 90, right: 90 },
        children: [new Paragraph({ children: inline(c, { size: 21, bold: i === 0 }),
                                   spacing: { before: 0, after: 0, line: 300 } })],
      })),
    })),
  });
}

// ---------- images ----------
// "path#w=300" sets the width in px (600 px ≈ text width)
async function image(ref) {
  const [rel, opt] = ref.split("#");
  const file = path.resolve(path.dirname(SRC), rel);
  const png = await sharp(fs.readFileSync(file), { density: 200 }).png().toBuffer();
  const meta = await sharp(png).metadata();
  const wPx = opt && /^w=\d+$/.test(opt) ? +opt.slice(2) : 600, hPx = Math.round(meta.height * wPx / meta.width);   // 600 px ≈ text width
  return new Paragraph({
    alignment: AlignmentType.CENTER, keepNext: true, spacing: { before: 120, after: 60 },
    children: [new ImageRun({ type: "png", data: png, transformation: { width: wPx, height: hPx } })],
  });
}

// ---------- parse ----------
async function build() {
  const lines = fs.readFileSync(SRC, "utf8").split("\n");
  const body = [];
  let i = 0;

  // cover: everything before the first "## "
  const cover = [];
  while (i < lines.length && !lines[i].startsWith("## ")) { if (lines[i].trim()) cover.push(lines[i]); i++; }
  const [title, subtitle] = cover[0].replace(/^# /, "").split("：");
  const c = (text, size, bold, before, after) => new Paragraph({
    alignment: AlignmentType.CENTER, spacing: { before, after },
    children: [new TextRun({ text, font: FONT, size, bold })] });
  body.push(c("嵌入式系統設計", 36, true, 2400, 200), c("期末專題報告", 30, false, 0, 1200),
            c(title, 52, true, 0, 300), c(subtitle, 30, false, 0, 1800));
  for (const l of cover.slice(2)) {
    if (l.startsWith("組員：")) {
      const names = l.replace("組員：", "").split("、");
      body.push(c("組員：" + names[0], 26, false, 0, 80));
      names.slice(1).forEach(n => body.push(c(n, 26, false, 0, 80)));
      body.push(c("", 26, false, 0, 200));
    } else body.push(c(l, 26, false, 0, 200));
  }
  body.push(new Paragraph({ children: [new PageBreak()] }));
  body.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 240 },
    children: [new TextRun({ text: "目錄", font: FONT, size: 32, bold: true })] }));
  body.push(new TableOfContents("目錄", { hyperlink: true, headingStyleRange: "1-2" }));
  body.push(new Paragraph({ children: [new PageBreak()] }));

  let firstH2 = true;
  while (i < lines.length) {
    const l = lines[i];
    if (!l.trim()) { i++; continue; }
    if (l.startsWith("## ")) {
      body.push(new Paragraph({ heading: HeadingLevel.HEADING_1, pageBreakBefore: !firstH2 && /^[一二三四五六七八]、|^參考/.test(l.slice(3)),
        children: [new TextRun({ text: l.slice(3), font: FONT })] }));
      firstH2 = false; i++; continue;
    }
    if (l.startsWith("### ")) {
      body.push(new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun({ text: l.slice(4), font: FONT })] }));
      i++; continue;
    }
    if (l.startsWith("```")) {
      const code = []; i++;
      while (i < lines.length && !lines[i].startsWith("```")) code.push(lines[i++]);
      i++;
      code.forEach((t, k) => body.push(new Paragraph({
        shading: { type: ShadingType.CLEAR, fill: CODE_FILL, color: "auto" },
        spacing: { before: k ? 0 : 60, after: k === code.length - 1 ? 160 : 0, line: 260 },
        keepNext: k < code.length - 1, keepLines: true,
        children: [new TextRun({ text: t || " ", font: MONO_FONT, size: 17 })] })));
      continue;
    }
    if (l.startsWith("|")) {
      const rows = [];
      while (i < lines.length && lines[i].startsWith("|")) {
        const cells = lines[i].trim().replace(/^\||\|$/g, "").split("|").map(s => s.trim());
        if (!cells.every(s => /^:?-+:?$/.test(s))) rows.push(cells);
        i++;
      }
      body.push(table(rows));
      body.push(new Paragraph({ spacing: { before: 0, after: 120 }, children: [] }));
      continue;
    }
    const img = l.match(/^!\[[^\]]*\]\(([^)]+)\)/);
    if (img) { body.push(await image(img[1])); i++; continue; }
    if (/^表 \d+　/.test(l)) {
      body.push(para(l, { align: AlignmentType.CENTER, bold: true, size: 22, before: 120, after: 80, keepNext: true }));
      i++; continue;
    }
    if (/^圖 \d+　/.test(l)) {
      body.push(para(l, { align: AlignmentType.CENTER, size: 22, after: 200 }));
      i++; continue;
    }
    if (/^(- |\d+\. )/.test(l)) {
      const numbered = /^\d+\. /.test(l);
      const ref = numbered ? "num" + i : "bullet";   // each numbered list restarts at 1
      while (i < lines.length && /^(- |\d+\. )/.test(lines[i])) {
        const t = lines[i].replace(/^(- |\d+\. )/, "");
        body.push(new Paragraph({ children: inline(t), spacing: { after: 80, line: 360 },
          numbering: { reference: ref, level: 0 } }));
        i++;
      }
      continue;
    }
    // plain paragraph (lines joined until a blank line)
    let t = l; i++;
    while (i < lines.length && lines[i].trim() && !/^(#|\||- |\d+\. |```|!\[|表 \d|圖 \d)/.test(lines[i])) t += lines[i++];
    body.push(para(t));
  }

  // one numbering reference per numbered list, so each restarts at 1
  const numberedStarts = [];
  lines.forEach((l, k) => { if (/^1\. /.test(l)) numberedStarts.push("num" + k); });

  const doc = new Document({
    features: { updateFields: true },
    styles: {
      default: { document: { run: { font: FONT, size: BODY } } },
      paragraphStyles: [
        { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
          run: { font: FONT, size: 32, bold: true },
          paragraph: { spacing: { before: 360, after: 200 }, keepNext: true, outlineLevel: 0 } },
        { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
          run: { font: FONT, size: 28, bold: true },
          paragraph: { spacing: { before: 280, after: 140 }, keepNext: true, outlineLevel: 1 } },
      ],
    },
    numbering: {
      config: [
        { reference: "bullet", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 480, hanging: 300 } } } }] },
        ...numberedStarts.map(ref => ({ reference: ref, levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.",
          alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 480, hanging: 360 } } } }] })),
      ],
    },
    sections: [{
      properties: { page: { size: { width: PAGE_W, height: 16838 },
                             margin: { top: 1300, bottom: 1300, left: MARGIN, right: MARGIN } } },
      footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER,
        children: [new TextRun({ children: [PageNumber.CURRENT], font: FONT, size: 20 })] })] }) },
      children: body,
    }],
  });
  fs.writeFileSync(OUT, await Packer.toBuffer(doc));
  console.log("wrote", OUT);
}

build().catch(e => { console.error(e); process.exit(1); });
