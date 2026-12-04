const { app, BrowserWindow, ipcMain, dialog, shell, Menu, nativeImage } = require('electron');
const path = require('path');
const fs = require('fs');
const chokidar = require('chokidar');
const { exportToWord } = require('./lib/wordExport');

let mainWindow;
let aboutWindow;
let checkForUpdatesManually = null;
let watcher;
let currentRootDir = null;
let fileExtensions = ['.md', '.txt'];

function createWindow() {
  mainWindow = new BrowserWindow({
    width: 1400,
    height: 900,
    title: 'LumaDesk',
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false,
      webviewTag: true,
    },
  });

  mainWindow.loadFile('renderer/index.html');

  // target=_blank / window.open → OS browser (we don't spawn extra windows).
  mainWindow.webContents.setWindowOpenHandler(({ url }) => {
    if (/^https?:/i.test(url)) shell.openExternal(url);
    return { action: 'deny' };
  });

  // In-window web viewing: a clicked http/https link navigates the window to
  // the page (renders reliably, unlike the embedded <webview>). History is
  // [index.html, page], so Back returns to the app and the renderer restores
  // the open document. Non-web schemes that somehow reach here go to the OS.
  mainWindow.webContents.on('will-navigate', (e, url) => {
    // Allow http/https to load in-window, and file: so Back (history.back())
    // can return to our own index.html. Other schemes go to the OS.
    if (/^(https?:|file:)/i.test(url)) return;
    e.preventDefault();
    shell.openExternal(url);
  });

  // Alt+← goes back from a web page to the app (only when there's web history).
  mainWindow.webContents.on('before-input-event', (e, input) => {
    if (input.type === 'keyDown' && input.alt && input.key === 'ArrowLeft'
        && mainWindow.webContents.canGoBack()) {
      e.preventDefault();
      mainWindow.webContents.goBack();
    }
  });

  // On a web page, inject a floating "Back to LumaDesk" button so there's a
  // visible way home (DOM injection, so site CSP doesn't block it).
  mainWindow.webContents.on('did-navigate', (_e, url) => {
    if (!/^https?:/i.test(url)) return;
    mainWindow.webContents.executeJavaScript(`
      (function () {
        if (document.getElementById('__lumadesk_back')) return;
        var b = document.createElement('button');
        b.id = '__lumadesk_back';
        b.textContent = '← Back to LumaDesk';
        b.style.cssText = 'position:fixed;top:12px;left:12px;z-index:2147483647;' +
          'padding:8px 14px;background:#1f2937;color:#fff;border:none;border-radius:8px;' +
          'font:600 13px system-ui,sans-serif;cursor:pointer;box-shadow:0 2px 10px rgba(0,0,0,.35)';
        b.addEventListener('click', function () { history.back(); });
        (document.body || document.documentElement).appendChild(b);
      })();
    `).catch(() => { /* page blocked injection; Alt+Left still works */ });
  });

  if (process.argv.includes('--dev')) {
    mainWindow.webContents.openDevTools();
  }
}

// ---- Auto update (GitHub Releases via electron-updater) ----
// Installed builds download in the background and offer a restart. The portable
// .exe can't replace itself, so it only points the user at the release page.
function setupAutoUpdate() {
  if (!app.isPackaged) return;
  const { autoUpdater } = require('electron-updater');
  const portable = !!process.env.PORTABLE_EXECUTABLE_FILE;
  autoUpdater.autoDownload = !portable;
  autoUpdater.autoInstallOnAppQuit = !portable;
  autoUpdater.on('error', (err) => console.error('Auto-update error:', err && err.message));
  autoUpdater.on('update-available', (info) => {
    if (!portable) return;
    dialog.showMessageBox(mainWindow, {
      type: 'info', buttons: ['Download', 'Later'], defaultId: 0, cancelId: 1,
      message: `LumaDesk ${info.version} is available`,
      detail: 'The portable version cannot update itself. Download the new version?',
    }).then((r) => {
      if (r.response === 0) shell.openExternal('https://github.com/ysrgozudeli/lumadesk/releases/latest');
    });
  });
  autoUpdater.on('update-downloaded', (info) => {
    dialog.showMessageBox(mainWindow, {
      type: 'info', buttons: ['Restart now', 'Later'], defaultId: 0, cancelId: 1,
      message: `LumaDesk ${info.version} is ready to install`,
      detail: 'Restart to update, or it will install the next time you close the app.',
    }).then((r) => { if (r.response === 0) autoUpdater.quitAndInstall(); });
  });
  checkForUpdatesManually = () => {
    const once = (ev, fn) => autoUpdater.once(ev, fn);
    once('update-not-available', () => dialog.showMessageBox(mainWindow, {
      type: 'info', message: 'You are up to date', detail: `LumaDesk ${app.getVersion()} is the latest version.` }));
    once('error', (err) => dialog.showMessageBox(mainWindow, {
      type: 'warning', message: 'Could not check for updates', detail: String(err && err.message || err) }));
    autoUpdater.checkForUpdates().catch(() => {});
  };
  autoUpdater.checkForUpdates().catch((e) => console.error('Update check failed:', e.message));
}

function showAbout() {
  if (aboutWindow && !aboutWindow.isDestroyed()) { aboutWindow.focus(); return; }
  aboutWindow = new BrowserWindow({
    width: 380, height: 460, resizable: false, minimizable: false, maximizable: false,
    parent: mainWindow, modal: false, autoHideMenuBar: true, title: 'About LumaDesk', show: false,
    icon: path.join(__dirname, 'assets', 'icon.png'),
    webPreferences: { contextIsolation: true, nodeIntegration: false, sandbox: true },
  });
  aboutWindow.setMenu(null);
  const iconUrl = require('url').pathToFileURL(path.join(__dirname, 'assets', 'icon.png')).href;
  aboutWindow.loadFile(path.join(__dirname, 'renderer', 'about.html'), {
    query: {
      version: app.getVersion(), electron: process.versions.electron, chrome: process.versions.chrome,
      node: process.versions.node, platform: `${process.platform} ${process.arch}`, icon: iconUrl,
    },
  });
  aboutWindow.once('ready-to-show', () => aboutWindow.show());
  aboutWindow.webContents.setWindowOpenHandler(({ url }) => {
    if (/^https:/i.test(url)) shell.openExternal(url);
    return { action: 'deny' };
  });
  aboutWindow.webContents.on('will-navigate', (e) => e.preventDefault());
}

function buildMenu() {
  const isMac = process.platform === 'darwin';
  const help = [
    { label: 'LumaDesk Website', click: () => shell.openExternal('https://peerluma.com') },
    { label: 'Release Notes', click: () => shell.openExternal('https://github.com/ysrgozudeli/lumadesk/releases') },
    { label: 'Report an Issue', click: () => shell.openExternal('https://github.com/ysrgozudeli/lumadesk/issues') },
    { type: 'separator' },
    { label: 'Check for Updates…', click: () => {
        if (checkForUpdatesManually) checkForUpdatesManually();
        else dialog.showMessageBox(mainWindow, { type: 'info', message: 'Updates are checked only in the installed app.' });
      } },
    { label: 'About LumaDesk', click: showAbout },
  ];
  // Items forward an action id to the renderer, which already owns the logic
  // (and the disabled states) for every command. Accelerators are display-only
  // (registerAccelerator:false) because the renderer handles those keys itself.
  const act = (label, action, accelerator) => ({
    label, accelerator, registerAccelerator: false,
    click: () => { if (mainWindow) mainWindow.webContents.send('menu-action', action); },
  });
  const template = [
    ...(isMac ? [{ label: app.name, submenu: [{ label: 'About LumaDesk', click: showAbout }, { type: 'separator' }, { role: 'quit' }] }] : []),
    { label: 'File', submenu: [
      act('Open Folder…', 'open-folder', 'CmdOrCtrl+O'),
      act('Open File…', 'open-file', 'CmdOrCtrl+Shift+O'),
      { type: 'separator' },
      act('Save', 'save', 'CmdOrCtrl+S'),
      { type: 'separator' },
      { label: 'Export', submenu: [
        act('Word (.docx)', 'export-word', 'CmdOrCtrl+E'),
        act('PowerPoint (.pptx)', 'export-ppt'),
        act('PDF', 'export-pdf', 'CmdOrCtrl+P'),
      ] },
      { type: 'separator' },
      isMac ? { role: 'close' } : { role: 'quit' },
    ] },
    { label: 'Edit', submenu: [
      act('Edit Document', 'edit', 'CmdOrCtrl+Shift+E'),
      { type: 'separator' },
      { role: 'undo' }, { role: 'redo' },
      { type: 'separator' },
      { role: 'cut' }, { role: 'copy' }, { role: 'paste' }, { role: 'selectAll' },
      { type: 'separator' },
      act('Find in Document', 'find', 'CmdOrCtrl+F'),
      act('Search Folder', 'search-folder'),
    ] },
    { label: 'View', submenu: [
      act('Back', 'back', 'Alt+Left'),
      act('Present', 'present', 'CmdOrCtrl+Shift+Enter'),
      act('File Type Filter…', 'filter'),
      { type: 'separator' },
      { role: 'zoomIn' }, { role: 'zoomOut' }, { role: 'resetZoom' },
      { type: 'separator' },
      { role: 'togglefullscreen' },
      { type: 'separator' },
      { role: 'reload' }, { role: 'toggleDevTools' },
    ] },
    { label: 'Tools', submenu: [
      act('Mermaid Playground', 'playground', 'CmdOrCtrl+M'),
    ] },
    { role: 'windowMenu' },
    { role: 'help', submenu: help },
  ];
  Menu.setApplicationMenu(Menu.buildFromTemplate(template));
}

app.whenReady().then(() => { buildMenu(); createWindow(); setupAutoUpdate(); });
app.on('window-all-closed', () => { if (process.platform !== 'darwin') app.quit(); });
app.on('activate', () => { if (BrowserWindow.getAllWindows().length === 0) createWindow(); });

// ---- IPC Handlers ----

ipcMain.handle('open-folder', async () => {
  const result = await dialog.showOpenDialog(mainWindow, {
    properties: ['openDirectory'],
    title: 'Select Documentation Folder',
  });
  if (result.canceled || result.filePaths.length === 0) return null;

  const dirPath = result.filePaths[0];
  currentRootDir = dirPath;
  setupWatcher(dirPath);
  return { path: dirPath, tree: scanDirectory(dirPath) };
});

ipcMain.handle('open-file', async () => {
  const exts = fileExtensions.map(e => e.replace(/^\./, ''));
  const result = await dialog.showOpenDialog(mainWindow, {
    properties: ['openFile'],
    title: 'Open File',
    filters: [
      { name: 'Documents', extensions: exts.length ? exts : ['md', 'txt'] },
      { name: 'All Files', extensions: ['*'] },
    ],
  });
  if (result.canceled || result.filePaths.length === 0) return null;

  const filePath = result.filePaths[0];
  try {
    const content = fs.readFileSync(filePath, 'utf-8');
    // Single-file mode: no folder tree, but still watch this file for
    // live auto-refresh on save.
    currentRootDir = null;
    setupFileWatcher(filePath);
    return {
      path: filePath,
      content,
      fileName: path.basename(filePath).replace(/\.[^.]+$/, ''),
    };
  } catch (err) {
    return { error: err.message };
  }
});

// Paths we just wrote ourselves — used to suppress the watcher's own
// 'file-changed' echo so saving from the in-app editor doesn't reload and
// clobber the user's cursor/scroll.
const selfWrites = new Map();

ipcMain.handle('write-file', async (_event, { path: filePath, content }) => {
  if (!filePath) return { error: 'No file path' };
  try {
    selfWrites.set(filePath, Date.now());
    fs.writeFileSync(filePath, content, 'utf-8');
    return { success: true };
  } catch (err) {
    return { error: err.message };
  }
});

ipcMain.handle('show-in-folder', async (_event, filePath) => {
  if (!filePath || !fs.existsSync(filePath)) {
    return { error: 'File not found' };
  }
  shell.showItemInFolder(filePath);
  return { success: true };
});

// Open a URL (or mailto:/tel: etc.) in the OS default handler.
ipcMain.handle('open-external', async (_event, url) => {
  try {
    await shell.openExternal(url);
    return { success: true };
  } catch (err) {
    return { error: err.message };
  }
});

// Resolve a relative link found in a document against the document's folder,
// so the renderer can decide whether it points at another local file to open.
ipcMain.handle('resolve-link', async (_event, { base, href }) => {
  try {
    const rel = decodeURIComponent(String(href).split(/[?#]/)[0]);
    const resolved = path.resolve(path.dirname(base), rel);
    let exists = false;
    try {
      exists = fs.statSync(resolved).isFile();
    } catch { /* missing path */ }
    return { path: resolved, exists };
  } catch (err) {
    return { error: err.message };
  }
});

// Read a local image referenced from a document and return it as a base64
// data URL, so the renderer can display images whose src is relative to the
// document's folder (the preview's own origin is renderer/index.html, so a
// bare "assets/pic.png" would otherwise resolve to the wrong place). Remote
// (http/https), data: and file: URLs are left untouched.
const IMAGE_MIME = {
  '.png': 'image/png', '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg',
  '.gif': 'image/gif', '.svg': 'image/svg+xml', '.webp': 'image/webp',
  '.bmp': 'image/bmp', '.ico': 'image/x-icon', '.avif': 'image/avif',
};
ipcMain.handle('read-image', async (_event, { base, src }) => {
  try {
    const raw = String(src).split(/[?#]/)[0];
    if (!raw || /^(data:|https?:|file:)/i.test(raw)) return { skip: true };
    const rel = decodeURIComponent(raw);
    const resolved = path.isAbsolute(rel) ? rel : path.resolve(path.dirname(base), rel);
    // Async + guarded so a slow disk, a network path or a huge/irregular file
    // can never block the main process (which would freeze the whole window).
    const stat = await fs.promises.stat(resolved);
    if (!stat.isFile()) return { error: 'not a file' };
    if (stat.size > 25 * 1024 * 1024) return { error: 'image too large' };
    const ext = path.extname(resolved).toLowerCase();
    const mime = IMAGE_MIME[ext] || 'application/octet-stream';
    const buf = await fs.promises.readFile(resolved);
    return { dataUrl: `data:${mime};base64,${buf.toString('base64')}` };
  } catch (err) {
    return { error: err.message };
  }
});

ipcMain.handle('read-file', async (_event, filePath) => {
  try {
    const content = fs.readFileSync(filePath, 'utf-8');
    return { content, fileName: path.basename(filePath, '.md') };
  } catch (err) {
    return { error: err.message };
  }
});

// Strip a leading YAML frontmatter block (--- ... ---) so Marp/Jekyll metadata
// doesn't get rendered as visible content at the top of the preview/PDF.
function stripFrontmatter(markdown) {
  return markdown.replace(/^﻿?---[ \t]*\r?\n[\s\S]*?\r?\n---[ \t]*(\r?\n|$)/, '');
}

// GitHub-style heading slug: lowercase, drop punctuation (keep letters,
// numbers, spaces, hyphens), spaces → hyphens. Matches the anchors that
// Table-of-Contents links like [Overview](#overview) point at.
function githubSlug(text) {
  return String(text)
    .trim()
    .toLowerCase()
    .replace(/[^\w\s-]/g, '') // strip punctuation (apostrophes, colons, etc.)
    .replace(/\s+/g, '-')
    .replace(/-+/g, '-');
}

ipcMain.handle('render-markdown', async (_event, markdown) => {
  const { Marked } = await import('marked');

  // marked v17 doesn't emit heading `id` attributes by default, so in-page
  // TOC anchor links have nothing to jump to. Add GitHub-style slug ids,
  // de-duplicated the same way GitHub does (append -1, -2, ...). Use a fresh
  // Marked instance per call so the slug counter doesn't leak between renders.
  const used = new Map();
  const md = new Marked({
    renderer: {
      heading({ tokens, depth }) {
        let text = this.parser.parseInline(tokens);
        const raw = tokens.map((t) => t.raw || t.text || '').join('');
        // Honor a Pandoc explicit id ({#my-id}) so TOC links that target it
        // work and the literal {#...} isn't shown; else fall back to a slug.
        const pandoc = raw.match(/\{#([^}]+)\}\s*$/);
        let slug;
        if (pandoc) {
          slug = pandoc[1].trim();
          text = text.replace(/\s*\{#[^}]+\}\s*$/, '');
        } else {
          slug = githubSlug(raw);
        }
        if (used.has(slug)) {
          const n = used.get(slug) + 1;
          used.set(slug, n);
          slug = `${slug}-${n}`;
        } else {
          used.set(slug, 0);
        }
        return `<h${depth} id="${slug}">${text}</h${depth}>\n`;
      },
    },
  });

  return md.parse(stripFrontmatter(markdown), { async: false });
});

ipcMain.handle('export-word', async (_event, { title, content, author }) => {
  const result = await dialog.showSaveDialog(mainWindow, {
    title: 'Export as Word Document',
    defaultPath: `${sanitizeFilename(title)}.docx`,
    filters: [{ name: 'Word Document', extensions: ['docx'] }],
  });
  if (result.canceled) return { canceled: true };

  try {
    await exportToWord({ title, content, author, savePath: result.filePath });
    return { success: true, path: result.filePath };
  } catch (err) {
    return { error: err.message };
  }
});

ipcMain.handle('export-word-with-images', async (_event, { title, content, author, mermaidImages, svgImages, basePath, bodyFont, bodySize, saveMermaidSidecar }) => {
  const result = await dialog.showSaveDialog(mainWindow, {
    title: 'Export as Word Document',
    defaultPath: `${sanitizeFilename(title)}.docx`,
    filters: [{ name: 'Word Document', extensions: ['docx'] }],
  });
  if (result.canceled) return { canceled: true };

  try {
    await exportToWord({ title, content, author, savePath: result.filePath, mermaidImages, svgImages, basePath, bodyFont, bodySize, saveMermaidSidecar });
    return { success: true, path: result.filePath };
  } catch (err) {
    return { error: err.message };
  }
});

ipcMain.handle('save-pptx', async (_event, { title, buffer }) => {
  const result = await dialog.showSaveDialog(mainWindow, {
    title: 'Export as PowerPoint',
    defaultPath: `${sanitizeFilename(title)}.pptx`,
    filters: [{ name: 'PowerPoint Presentation', extensions: ['pptx'] }],
  });
  if (result.canceled) return { canceled: true };

  try {
    fs.writeFileSync(result.filePath, Buffer.from(buffer));
    return { success: true, path: result.filePath };
  } catch (err) {
    return { error: err.message };
  }
});

ipcMain.handle('export-pdf', async (_event, { title, html, slides }) => {
  const result = await dialog.showSaveDialog(mainWindow, {
    title: 'Export as PDF',
    defaultPath: `${sanitizeFilename(title)}.pdf`,
    filters: [{ name: 'PDF Document', extensions: ['pdf'] }],
  });
  if (result.canceled) return { canceled: true };

  try {
    // Create a hidden window with only the document content
    const printWin = new BrowserWindow({
      width: 800,
      height: 600,
      show: false,
      webPreferences: {
        nodeIntegration: false,
        contextIsolation: true,
      },
    });

    // Slide decks: one slide per page (break at each "---" -> <hr>), landscape,
    // and no injected header/footer so the deck's own cover leads page 1.
    const slideCss = slides ? `
  hr { break-after: page; page-break-after: always; border: 0; height: 0; margin: 0; visibility: hidden; }
  body > *:last-child { page-break-after: auto; }
  @page { margin: 1.5cm; }
` : `  @page { margin: 1.5cm; }`;
    const headerHtml = slides ? '' : `  <div class="header">
    <h1>${title.replace(/</g, '&lt;')}</h1>
    <div class="meta">Exported ${new Date().toLocaleDateString()}</div>
  </div>`;
    const footerHtml = slides ? '' : `  <div class="footer">Exported from LumaDesk &mdash; <a href="https://peerluma.com">peerluma.com</a></div>`;

    const styledHtml = `<!DOCTYPE html>
<html><head><meta charset="UTF-8"><title>${title}</title>
<style>
  * { box-sizing: border-box; margin: 0; padding: 0; }
  body {
    font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
    color: #1f2937; line-height: 1.7; font-size: 11pt;
    padding: 0; background: white;
  }
  .header { margin-bottom: 1.5em; padding-bottom: 0.8em; border-bottom: 2px solid #e5e7eb; }
  .header h1 { font-size: 22pt; margin-bottom: 0.2em; }
  .header .meta { color: #6b7280; font-size: 9pt; }
  h1 { font-size: 18pt; border-bottom: 1px solid #e5e7eb; padding-bottom: 0.25em; margin: 1.2em 0 0.4em; }
  h2 { font-size: 14pt; border-bottom: 1px solid #e5e7eb; padding-bottom: 0.2em; margin: 1em 0 0.4em; }
  h3 { font-size: 12pt; margin: 0.8em 0 0.3em; }
  h4 { font-size: 11pt; margin: 0.8em 0 0.3em; }
  p { margin: 0.5em 0; }
  a { color: #2563eb; text-decoration: none; }
  code { background: #f3f4f6; padding: 1px 4px; border-radius: 3px; font-family: Consolas, monospace; font-size: 0.9em; }
  pre { background: #f3f4f6; padding: 12px 16px; border-radius: 6px; overflow-x: auto; margin: 0.8em 0; border-left: 4px solid #d1d5db; }
  pre code { background: none; padding: 0; font-size: 9pt; }
  blockquote { margin: 0.8em 0; padding: 0.4em 1em; border-left: 4px solid #d1d5db; background: #f9fafb; color: #4b5563; }
  table { width: 100%; border-collapse: collapse; margin: 0.8em 0; font-size: 10pt; }
  th, td { border: 1px solid #d1d5db; padding: 6px 10px; text-align: left; }
  th { background: #e2e8f0; font-weight: 600; }
  tr:nth-child(even) { background: #f8fafc; }
  ul, ol { margin: 0.4em 0; padding-left: 1.8em; }
  li { margin: 0.15em 0; }
  hr { margin: 1.5em 0; border: none; border-top: 1px solid #e5e7eb; }
  img, svg { max-width: 100%; height: auto; }
  .mermaid-diagram { text-align: center; margin: 1em 0; }
  .mermaid-diagram svg { max-width: 100%; height: auto; }
  .footer { margin-top: 2em; padding-top: 0.8em; border-top: 1px solid #e5e7eb; color: #9ca3af; font-size: 8pt; text-align: center; }
${slideCss}
</style>
</head><body>
${headerHtml}
  ${html}
${footerHtml}
</body></html>`;

    await printWin.loadURL('data:text/html;charset=utf-8,' + encodeURIComponent(styledHtml));

    // Wait for images/content to load
    await new Promise(resolve => setTimeout(resolve, 500));

    const pdfData = await printWin.webContents.printToPDF({
      printBackground: true,
      pageSize: 'A4',
    });

    printWin.close();
    fs.writeFileSync(result.filePath, pdfData);
    return { success: true, path: result.filePath };
  } catch (err) {
    return { error: err.message };
  }
});

ipcMain.handle('get-recent-folder', () => {
  return currentRootDir;
});

ipcMain.handle('rescan-folder', async () => {
  if (!currentRootDir) return null;
  return { path: currentRootDir, tree: scanDirectory(currentRootDir) };
});

// Search the open folder by file name and file contents. Returns a flat list
// of matching files; each with any name match flagged and up to a few matching
// content lines (with line numbers) for preview/jump-to.
ipcMain.handle('search-folder', async (_event, options) => {
  // Back-compat: a bare string means "search names and content".
  const opts = typeof options === 'string' ? { query: options } : (options || {});
  const q = String(opts.query || '').trim().toLowerCase();
  const matchName = opts.matchName !== false;
  const matchContent = opts.matchContent !== false;
  if (!currentRootDir || !q || (!matchName && !matchContent)) return { results: [] };

  const MAX_RESULTS = 500;
  const MAX_SNIPPETS = 5;
  const results = [];

  function walk(dir) {
    if (results.length >= MAX_RESULTS) return;
    let items;
    try {
      items = fs.readdirSync(dir, { withFileTypes: true });
    } catch {
      return;
    }

    const dirs = items.filter(i => i.isDirectory() && !i.name.startsWith('.'));
    const files = items.filter(i => i.isFile() && fileExtensions.some(ext => i.name.endsWith(ext)));

    for (const file of files) {
      if (results.length >= MAX_RESULTS) return;
      const full = path.join(dir, file.name);
      const nameMatch = matchName && file.name.toLowerCase().includes(q);

      const snippets = [];
      let totalContentMatches = 0;
      if (matchContent) {
        try {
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
      if (results.length >= MAX_RESULTS) return;
      walk(path.join(dir, d.name));
    }
  }

  walk(currentRootDir);
  return { results, truncated: results.length >= MAX_RESULTS };
});

ipcMain.handle('get-extensions', () => fileExtensions);

ipcMain.handle('set-extensions', async (_event, extensions) => {
  fileExtensions = extensions.map(e => e.startsWith('.') ? e : '.' + e).filter(Boolean);
  if (currentRootDir) {
    const tree = scanDirectory(currentRootDir);
    mainWindow.webContents.send('tree-changed', tree);
    return { path: currentRootDir, tree };
  }
  return null;
});

// ---- File Scanner ----

function scanDirectory(dirPath, depth = 0) {
  const entries = [];
  let items;

  try {
    items = fs.readdirSync(dirPath, { withFileTypes: true });
  } catch {
    return entries;
  }

  // Sort: directories first, then files; both alphabetically (numbered prefixes sort naturally)
  const dirs = items.filter(i => i.isDirectory() && !i.name.startsWith('.')).sort((a, b) => a.name.localeCompare(b.name));
  const files = items.filter(i => i.isFile() && fileExtensions.some(ext => i.name.endsWith(ext))).sort((a, b) => a.name.localeCompare(b.name));

  for (const dir of dirs) {
    const fullPath = path.join(dirPath, dir.name);
    const children = scanDirectory(fullPath, depth + 1);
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

function sanitizeFilename(name) {
  return name.replace(/[^a-zA-Z0-9-_ ]/g, '').substring(0, 100).trim();
}

// ---- File Watcher ----

function setupWatcher(dirPath) {
  if (watcher) watcher.close();

  watcher = chokidar.watch(dirPath, {
    ignored: /(^|[\/\\])\./,
    persistent: true,
    ignoreInitial: true,
    depth: 10,
  });

  watcher.on('change', (filePath) => {
    if (isSelfWrite(filePath)) return;
    if (fileExtensions.some(ext => filePath.endsWith(ext)) && mainWindow) {
      mainWindow.webContents.send('file-changed', filePath);
    }
  });

  watcher.on('add', () => notifyTreeChange());
  watcher.on('unlink', () => notifyTreeChange());
  watcher.on('addDir', () => notifyTreeChange());
  watcher.on('unlinkDir', () => notifyTreeChange());
}

// Watch a single file (single-file open mode) for live refresh on save.
function setupFileWatcher(filePath) {
  if (watcher) watcher.close();

  watcher = chokidar.watch(filePath, {
    persistent: true,
    ignoreInitial: true,
  });

  watcher.on('change', () => {
    if (isSelfWrite(filePath)) return;
    if (mainWindow) mainWindow.webContents.send('file-changed', filePath);
  });
}

// True if we wrote this path within the last couple of seconds (own-save echo).
function isSelfWrite(filePath) {
  const ts = selfWrites.get(filePath);
  if (ts == null) return false;
  if (Date.now() - ts < 2000) return true;
  selfWrites.delete(filePath);
  return false;
}

let treeChangeTimeout;
function notifyTreeChange() {
  clearTimeout(treeChangeTimeout);
  treeChangeTimeout = setTimeout(() => {
    if (currentRootDir && mainWindow) {
      mainWindow.webContents.send('tree-changed', scanDirectory(currentRootDir));
    }
  }, 500);
}
