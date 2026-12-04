const test = require('node:test');
const assert = require('node:assert/strict');
const { scanTree, searchFolder, cleanDisplayName } = require('../lib/fileScanner');
const { LIMITS } = require('../lib/limits');
const { makeTree, cleanup } = require('./helpers');

const EXTS = ['.md', '.txt'];
const names = (tree) => tree.map((e) => e.name);

test('cleanDisplayName strips numeric prefixes', () => {
  assert.equal(cleanDisplayName('01-Getting Started'), 'Getting Started');
  assert.equal(cleanDisplayName('02_Setup'), 'Setup');
  assert.equal(cleanDisplayName('3. Intro'), 'Intro');
  assert.equal(cleanDisplayName('Readme'), 'Readme');
});

test('scanTree lists matching files, skips ignored folders, hides empty folders', () => {
  const root = makeTree({
    '01-Guide/02-Install.md': 'x',
    'node_modules/pkg/readme.md': 'x',
    '.git/notes.md': 'x',
    'empty/data.json': '{}',
    'top.txt': 'x',
    'ignored.png': 'x',
  });
  try {
    const { tree, truncated } = scanTree(root, EXTS);
    assert.equal(truncated, false);
    assert.deepEqual(names(tree), ['Guide', 'top']); // folders first, prefixes stripped
    assert.deepEqual(names(tree[0].children), ['Install']);
  } finally { cleanup(root); }
});

test('scanTree stops at the file limit and reports truncation', () => {
  const files = {};
  for (let i = 0; i < 12; i++) files[`f${String(i).padStart(2, '0')}.md`] = 'x';
  const root = makeTree(files);
  const saved = LIMITS.maxFiles;
  LIMITS.maxFiles = 5;
  try {
    const { tree, truncated } = scanTree(root, EXTS);
    assert.equal(tree.length, 5);
    assert.equal(truncated, true);
  } finally { LIMITS.maxFiles = saved; cleanup(root); }
});

test('scanTree stops at the depth limit', () => {
  const root = makeTree({ 'a/b/c/d/deep.md': 'x', 'a/shallow.md': 'x' });
  const saved = LIMITS.maxDepth;
  LIMITS.maxDepth = 1;
  try {
    const { tree, truncated } = scanTree(root, EXTS);
    assert.equal(truncated, true);
    const flat = JSON.stringify(tree);
    assert.ok(flat.includes('shallow'));
    assert.ok(!flat.includes('deep'));
  } finally { LIMITS.maxDepth = saved; cleanup(root); }
});

test('searchFolder matches names and content with line numbers', () => {
  const root = makeTree({
    'alpha.md': 'one\nthe Needle is here\nthree',
    'needle-name.md': 'nothing',
    'other.md': 'nope',
  });
  try {
    const both = searchFolder(root, { query: 'needle' }, EXTS).results;
    assert.deepEqual(both.map((r) => r.rawName).sort(), ['alpha.md', 'needle-name.md']);
    const content = both.find((r) => r.rawName === 'alpha.md');
    assert.equal(content.snippets[0].line, 2);
    assert.equal(content.nameMatch, false);

    const nameOnly = searchFolder(root, { query: 'needle', matchContent: false }, EXTS).results;
    assert.deepEqual(nameOnly.map((r) => r.rawName), ['needle-name.md']);
    assert.deepEqual(searchFolder(root, { query: '' }, EXTS).results, []);
  } finally { cleanup(root); }
});

test('searchFolder skips content of oversized files and flags the file limit', () => {
  const root = makeTree({ 'big.md': 'needle ' + 'x'.repeat(200), 'a.md': 'needle', 'b.md': 'needle' });
  const savedBytes = LIMITS.searchMaxFileBytes;
  const savedFiles = LIMITS.searchMaxFiles;
  try {
    LIMITS.searchMaxFileBytes = 100;
    const r = searchFolder(root, { query: 'needle' }, EXTS).results.map((x) => x.rawName).sort();
    assert.deepEqual(r, ['a.md', 'b.md']); // big.md too large to search

    LIMITS.searchMaxFileBytes = savedBytes;
    LIMITS.searchMaxFiles = 2;
    assert.equal(searchFolder(root, { query: 'needle' }, EXTS).truncated, true);
  } finally { LIMITS.searchMaxFileBytes = savedBytes; LIMITS.searchMaxFiles = savedFiles; cleanup(root); }
});
