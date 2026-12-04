const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('fs');
const path = require('path');
const JSZip = require('jszip');
const { exportToWord } = require('../lib/wordExport');
const { makeTree, cleanup } = require('./helpers');

test('exportToWord writes a .docx with headings, table text and the footer', async () => {
  const root = makeTree({});
  try {
    const savePath = path.join(root, 'out.docx');
    await exportToWord({
      title: 'Doc',
      content: '# Heading One\n\nSome **bold** text.\n\n| A | B |\n|---|---|\n| cell1 | cell2 |\n',
      savePath,
    });
    const zip = await JSZip.loadAsync(fs.readFileSync(savePath));
    const body = await zip.file('word/document.xml').async('string');
    assert.match(body, /Heading One/);
    assert.match(body, /cell1/);
    assert.match(body, /Exported from LumaDesk/);
    assert.match(body, /maislog\.dev/);
  } finally { cleanup(root); }
});
