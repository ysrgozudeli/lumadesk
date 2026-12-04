const test = require('node:test');
const assert = require('node:assert/strict');
const { renderMarkdown, stripFrontmatter, githubSlug } = require('../lib/markdown');

test('githubSlug matches GitHub anchors', () => {
  assert.equal(githubSlug("What's New? v2.0"), 'whats-new-v20');
  assert.equal(githubSlug('  Getting   Started '), 'getting-started');
});

test('stripFrontmatter removes a leading YAML block only', () => {
  assert.equal(stripFrontmatter('---\ntitle: x\n---\n# Hi'), '# Hi');
  assert.equal(stripFrontmatter('# Hi\n---\nnot front matter\n---'), '# Hi\n---\nnot front matter\n---');
});

test('headings get ids, duplicates are numbered like GitHub', async () => {
  const html = await renderMarkdown('# Intro\n\n## Setup\n\n## Setup');
  assert.match(html, /<h1 id="intro">Intro<\/h1>/);
  assert.match(html, /<h2 id="setup">Setup<\/h2>/);
  assert.match(html, /<h2 id="setup-1">Setup<\/h2>/);
});

test('Pandoc {#id} is honored and not shown', async () => {
  const html = await renderMarkdown('# Overview {#top}');
  assert.match(html, /<h1 id="top">Overview<\/h1>/);
});

test('frontmatter is hidden and ids do not leak between renders', async () => {
  const html = await renderMarkdown('---\ntitle: T\n---\n# Intro');
  assert.ok(!html.includes('title: T'));
  assert.match(html, /id="intro"/); // not "intro-1" from an earlier render
});
