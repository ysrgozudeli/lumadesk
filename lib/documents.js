// Loading a document for the viewer.
const fs = require('fs');
const path = require('path');
const { LIMITS, assertReadable } = require('./limits');

// Word files (.docx) are converted to HTML
// (read-only); everything else is plain text for the Markdown pipeline.
async function loadDocument(filePath) {
  const ext = path.extname(filePath).toLowerCase();
  const fileName = path.basename(filePath, path.extname(filePath));
  assertReadable(filePath, ext === '.docx' ? LIMITS.maxDocxBytes : LIMITS.maxTextBytes);
  if (ext === '.docx') {
    const mammoth = require('mammoth');
    const { value } = await mammoth.convertToHtml({ path: filePath });
    return { content: '', html: value, readOnly: true, kind: 'docx', fileName };
  }
  return { content: fs.readFileSync(filePath, 'utf-8'), fileName };
}

module.exports = { loadDocument };
