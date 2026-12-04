const fs = require('fs');
const os = require('os');
const path = require('path');

// Create a temp folder tree from { 'a/b.md': 'text', ... } and return its root.
function makeTree(files) {
  const root = fs.mkdtempSync(path.join(os.tmpdir(), 'lumadesk-test-'));
  for (const [rel, content] of Object.entries(files)) {
    const full = path.join(root, rel);
    fs.mkdirSync(path.dirname(full), { recursive: true });
    fs.writeFileSync(full, content);
  }
  return root;
}

const cleanup = (root) => fs.rmSync(root, { recursive: true, force: true });

module.exports = { makeTree, cleanup };
