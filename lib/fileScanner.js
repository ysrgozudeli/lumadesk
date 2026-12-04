// Folder scanning and folder-wide search, bounded by the limits in ./limits.
const fs = require('fs');
const path = require('path');
const { LIMITS, skipDir } = require('./limits');

let lastScanTruncated = false;

// Internal recursive scan. Use scanTree() from outside.
function scanDirectory(dirPath, fileExtensions, depth = 0, budget = null) {
  if (!budget) { budget = { files: 0, dirs: 0 }; lastScanTruncated = false; }
  const entries = [];
  if (depth > LIMITS.maxDepth || budget.dirs >= LIMITS.maxDirs || budget.files >= LIMITS.maxFiles) {
    lastScanTruncated = true;
    return entries;
  }
  budget.dirs++;
  let items;

  try {
    items = fs.readdirSync(dirPath, { withFileTypes: true });
  } catch {
    return entries;
  }

  // Sort: directories first, then files; both alphabetically (numbered prefixes sort naturally)
  const dirs = items.filter(i => i.isDirectory() && !skipDir(i.name)).sort((a, b) => a.name.localeCompare(b.name));
  const files = items.filter(i => i.isFile() && fileExtensions.some(ext => i.name.endsWith(ext))).sort((a, b) => a.name.localeCompare(b.name));

  for (const dir of dirs) {
    const fullPath = path.join(dirPath, dir.name);
    const children = scanDirectory(fullPath, fileExtensions, depth + 1, budget);
    if (children.length > 0) { // Only show folders that contain .md files
      entries.push({
        type: 'folder',
        name: cleanDisplayName(dir.name),
        rawName: dir.name,
        path: fullPath,
        children,
      });
    }
  }

  for (const file of files) {
    if (budget.files >= LIMITS.maxFiles) { lastScanTruncated = true; break; }
    budget.files++;
    entries.push({
      type: 'file',
      name: cleanDisplayName(file.name.replace(/\.[^.]+$/, '')),
      rawName: file.name,
      path: path.join(dirPath, file.name),
    });
  }

  return entries;
}

/**
 * Remove leading number prefixes like "01-", "02_", "1. "
 */
function cleanDisplayName(name) {
  return name.replace(/^\d+[-_.\s]+/, '').trim();
}


// Scan a folder into a tree. Returns { tree, truncated } (truncated = a limit was hit).
function scanTree(dirPath, fileExtensions) {
  const tree = scanDirectory(dirPath, fileExtensions);
  return { tree, truncated: lastScanTruncated };
}

// Search the open folder by file name and file contents. Returns a flat list
// of matching files; each with any name match flagged and up to a few matching
// content lines (with line numbers) for preview/jump-to.
function searchFolder(rootDir, options, fileExtensions) {
  // Back-compat: a bare string means "search names and content".
  const opts = typeof options === 'string' ? { query: options } : (options || {});
  const q = String(opts.query || '').trim().toLowerCase();
  const matchName = opts.matchName !== false;
  const matchContent = opts.matchContent !== false;
  if (!rootDir || !q || (!matchName && !matchContent)) return { results: [] };

  const MAX_RESULTS = 500;
  const MAX_SNIPPETS = 5;
  const results = [];
  let filesExamined = 0;
  let limited = false;

  function walk(dir, depth = 0) {
    if (results.length >= MAX_RESULTS) return;
    if (depth > LIMITS.maxDepth) { limited = true; return; }
    let items;
    try {
      items = fs.readdirSync(dir, { withFileTypes: true });
    } catch {
      return;
    }

    const dirs = items.filter(i => i.isDirectory() && !skipDir(i.name));
    const files = items.filter(i => i.isFile() && fileExtensions.some(ext => i.name.endsWith(ext)));

    for (const file of files) {
      if (results.length >= MAX_RESULTS) return;
      if (++filesExamined > LIMITS.searchMaxFiles) { limited = true; return; }
      const full = path.join(dir, file.name);
      const nameMatch = matchName && file.name.toLowerCase().includes(q);

      const snippets = [];
      let totalContentMatches = 0;
      if (matchContent && !/\.docx$/i.test(file.name)) {
        try {
          if (fs.statSync(full).size > LIMITS.searchMaxFileBytes) throw new Error('too large to search');
          const content = fs.readFileSync(full, 'utf-8');
          const lines = content.split(/\r?\n/);
          for (let i = 0; i < lines.length; i++) {
            if (lines[i].toLowerCase().includes(q)) {
              totalContentMatches++;
              if (snippets.length < MAX_SNIPPETS) {
                snippets.push({ line: i + 1, text: lines[i].trim().slice(0, 200) });
              }
            }
          }
        } catch {
          // Unreadable file — name match (if any) still counts.
        }
      }

      if (nameMatch || totalContentMatches > 0) {
        results.push({
          path: full,
          name: cleanDisplayName(file.name.replace(/\.[^.]+$/, '')),
          rawName: file.name,
          nameMatch,
          snippets,
          totalContentMatches,
        });
      }
    }

    for (const d of dirs) {
      if (results.length >= MAX_RESULTS || filesExamined > LIMITS.searchMaxFiles) return;
      walk(path.join(dir, d.name), depth + 1);
    }
  }

  walk(rootDir);
  return { results, truncated: limited || results.length >= MAX_RESULTS };
}

module.exports = { scanTree, searchFolder, cleanDisplayName };
