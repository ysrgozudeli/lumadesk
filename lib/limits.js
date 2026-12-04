// Safety limits: opening a huge or system-level folder (or a giant file) must
// not freeze the app. Every scan, search and read is bounded by these.
const fs = require('fs');

const LIMITS = {
  maxDepth: 8,                    // folder nesting scanned/watched
  maxFiles: 2000,                 // files listed in the tree
  maxDirs: 3000,                  // folders visited per scan
  maxTextBytes: 5 * 1024 * 1024,  // .md/.txt opened in the viewer
  maxDocxBytes: 25 * 1024 * 1024, // .docx opened in the viewer
  searchMaxFiles: 2000,           // files examined by a content search
  searchMaxFileBytes: 1024 * 1024, // per-file size read during search
};
// Folders that are never worth scanning for documents.
const SKIP_DIRS = new Set(['node_modules', 'dist', 'build', 'target', 'out', 'venv', '__pycache__', '$recycle.bin', 'system volume information']);
const skipDir = (name) => name.startsWith('.') || SKIP_DIRS.has(name.toLowerCase());

const fmtMB = (b) => (b / 1024 / 1024).toFixed(b < 10 * 1024 * 1024 ? 1 : 0) + ' MB';
function assertReadable(filePath, maxBytes) {
  const { size } = fs.statSync(filePath);
  if (size > maxBytes) {
    throw new Error(`File is too large to open (${fmtMB(size)}; limit is ${fmtMB(maxBytes)}).`);
  }
}


module.exports = { LIMITS, SKIP_DIRS, skipDir, assertReadable };
