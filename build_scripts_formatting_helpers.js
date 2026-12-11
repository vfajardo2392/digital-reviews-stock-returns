const fs = require('fs');
const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType,
  Table, TableRow, TableCell, WidthType, BorderStyle, ImageRun,
  Header, Footer, PageNumber, ShadingType, VerticalAlign
} = require('docx');

const FONT = "Times New Roman";
const BODY_SIZE = 22; // 11pt
const SMALL_SIZE = 18; // 9pt for table notes
const TABLE_SIZE = 20; // 10pt table body

// ---------- inline markdown parser (bold/italic) ----------
function parseInline(text, baseOpts = {}) {
  // split on **bold** and *italic* without breaking unicode
  const tokens = [];
  let i = 0;
  let buf = '';
  const flush = (opts) => {
    if (buf.length) tokens.push({ text: buf, ...opts });
    buf = '';
  };
  while (i < text.length) {
    if (text.startsWith('**', i)) {
      flush(baseOpts);
      const end = text.indexOf('**', i + 2);
      if (end === -1) { buf += text.slice(i); i = text.length; break; }
      tokens.push({ text: text.slice(i + 2, end), bold: true, ...baseOpts });
      i = end + 2;
    } else if (text[i] === '*' && text[i+1] !== '*') {
      const end = text.indexOf('*', i + 1);
      if (end === -1) { buf += text.slice(i); i = text.length; break; }
      flush(baseOpts);
      tokens.push({ text: text.slice(i + 1, end), italics: true, ...baseOpts });
      i = end + 1;
    } else {
      buf += text[i];
      i++;
    }
  }
  flush(baseOpts);
  return tokens.map(t => new TextRun({ font: FONT, size: BODY_SIZE, ...t }));
}

function P(text, opts = {}) {
  const { align, spacingAfter = 200, size, bold, italics, indent } = opts;
  return new Paragraph({
    alignment: align || AlignmentType.JUSTIFIED,
    spacing: { after: spacingAfter, line: 288, lineRule: "auto" },
    indent: indent ? { firstLine: 360 } : undefined,
    children: size || bold || italics
      ? [new TextRun({ text, font: FONT, size: size || BODY_SIZE, bold, italics })]
      : parseInline(text),
  });
}

function H1(text, num) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_1,
    spacing: { before: 360, after: 180 },
    children: [new TextRun({ text: (num ? num + '. ' : '') + text, font: FONT, size: 26, bold: true })],
  });
}
function H2(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_2,
    spacing: { before: 260, after: 140 },
    children: [new TextRun({ text, font: FONT, size: 24, bold: true, italics: true })],
  });
}

function EQ(text) {
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 120, after: 120 },
    children: [new TextRun({ text, font: "Cambria Math", size: BODY_SIZE, italics: true })],
  });
}

function tableLabel(num, title) {
  return [
    new Paragraph({ spacing: { before: 240, after: 0 }, children: [new TextRun({ text: `Table ${num}`, font: FONT, size: BODY_SIZE, bold: true })] }),
    new Paragraph({ spacing: { before: 0, after: 120 }, children: [new TextRun({ text: title, font: FONT, size: BODY_SIZE, italics: true })] }),
  ];
}

function figureLabel(num, title) {
  return [
    new Paragraph({ spacing: { before: 240, after: 0 }, alignment: AlignmentType.CENTER, children: [new TextRun({ text: `Figure ${num}`, font: FONT, size: BODY_SIZE, bold: true })] }),
    new Paragraph({ spacing: { before: 0, after: 120 }, alignment: AlignmentType.CENTER, children: [new TextRun({ text: title, font: FONT, size: BODY_SIZE, italics: true })] }),
  ];
}

function note(text) {
  return new Paragraph({
    spacing: { before: 120, after: 240 },
    children: parseInline(text, { size: SMALL_SIZE }),
  });
}

// ---------- table builder ----------
function cell(text, opts = {}) {
  const { bold = false, shaded = false, width, align = AlignmentType.LEFT, vAlign } = opts;
  return new TableCell({
    width: width ? { size: width, type: WidthType.DXA } : undefined,
    shading: shaded ? { type: ShadingType.CLEAR, fill: "E8E8E8" } : undefined,
    verticalAlign: vAlign || VerticalAlign.CENTER,
    margins: { top: 60, bottom: 60, left: 100, right: 100 },
    children: [new Paragraph({
      alignment: align,
      children: [new TextRun({ text, font: FONT, size: TABLE_SIZE, bold })],
    })],
  });
}

function buildTable(headers, rows, widths) {
  const headerRow = new TableRow({
    tableHeader: true,
    children: headers.map((h, idx) => cell(h, { bold: true, shaded: true, width: widths ? widths[idx] : undefined, align: AlignmentType.CENTER })),
  });
  const dataRows = rows.map(r => new TableRow({
    children: r.map((v, idx) => cell(String(v), { width: widths ? widths[idx] : undefined, align: idx === 0 ? AlignmentType.LEFT : AlignmentType.CENTER })),
  }));
  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [headerRow, ...dataRows],
    borders: {
      top: { style: BorderStyle.SINGLE, size: 4, color: "000000" },
      bottom: { style: BorderStyle.SINGLE, size: 4, color: "000000" },
      left: { style: BorderStyle.NONE },
      right: { style: BorderStyle.NONE },
      insideHorizontal: { style: BorderStyle.SINGLE, size: 2, color: "AAAAAA" },
      insideVertical: { style: BorderStyle.NONE },
    },
  });
}

module.exports = { P, H1, H2, EQ, tableLabel, figureLabel, note, buildTable, parseInline, FONT, BODY_SIZE };
