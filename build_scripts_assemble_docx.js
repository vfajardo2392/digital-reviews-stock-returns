const fs = require('fs');
const { Document, Packer, SectionType } = require('docx');
const bodyChildren = require('./main.js');
const { buildReferences } = require('./references.js');

const allChildren = [...bodyChildren, ...buildReferences()];

const doc = new Document({
  styles: {
    default: {
      document: { run: { font: "Times New Roman", size: 22 } },
      heading1: { run: { font: "Times New Roman", size: 26, bold: true, color: "000000" }, paragraph: { spacing: { before: 360, after: 180 } } },
      heading2: { run: { font: "Times New Roman", size: 24, bold: true, italics: true, color: "000000" }, paragraph: { spacing: { before: 260, after: 140 } } },
    },
  },
  sections: [
    {
      properties: {
        page: {
          size: { width: 12240, height: 15840 },
          margin: { top: 1440, bottom: 1440, left: 1440, right: 1440 },
        },
      },
      children: allChildren,
    },
  ],
});

Packer.toBuffer(doc).then(buf => {
  fs.writeFileSync('./output.docx', buf);
  console.log('wrote output.docx', buf.length, 'bytes');
});
