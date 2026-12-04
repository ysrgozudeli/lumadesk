const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('fs');
const path = require('path');
const docx = require('docx');
const { loadDocument } = require('../lib/documents');
const { LIMITS } = require('../lib/limits');
const { makeTree, cleanup } = require('./helpers');

test('loads a Markdown file as text', async () => {
  const root = makeTree({ 'note.md': '# Hi' });
  try {
    const doc = await loadDocument(path.join(root, 'note.md'));
    assert.equal(doc.content, '# Hi');
    assert.equal(doc.fileName, 'note');
    assert.equal(doc.readOnly, undefined);
  } finally { cleanup(root); }
});

test('rejects files over the size limit with a clear message', async () => {
  const root = makeTree({ 'big.md': 'x'.repeat(50) });
  const saved = LIMITS.maxTextBytes;
  LIMITS.maxTextBytes = 10;
  try {
    await assert.rejects(loadDocument(path.join(root, 'big.md')), /too large to open/);
  } finally { LIMITS.maxTextBytes = saved; cleanup(root); }
});

test('converts a .docx to read-only HTML', async () => {
  const root = makeTree({});
  try {
    const file = path.join(root, 'report.docx');
    const d = new docx.Document({ sections: [{ children: [
      new docx.Paragraph({ text: 'Quarterly Report', heading: docx.HeadingLevel.HEADING_1 }),
      new docx.Paragraph({ children: [new docx.TextRun({ text: 'Important', bold: true })] }),
    ] }] });
    fs.writeFileSync(file, await docx.Packer.toBuffer(d));
    const doc = await loadDocument(file);
    assert.equal(doc.readOnly, true);
    assert.equal(doc.fileName, 'report');
    assert.match(doc.html, /<h1>Quarterly Report<\/h1>/);
    assert.match(doc.html, /<strong>Important<\/strong>/);
  } finally { cleanup(root); }
});
