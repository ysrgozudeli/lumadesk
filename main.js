const { app, BrowserWindow, ipcMain, dialog, shell, Menu } = require('electron');
const path = require('path');
const fs = require('fs');
const chokidar = require('chokidar');
const { exportToWord } = require('./lib/wordExport');
const { LIMITS, skipDir } = require('./lib/limits');
const { loadDocument } = require('./lib/documents');
const { renderMarkdown } = require('./lib/markdown');
const { scanTree, searchFolder } = require('./lib/fileScanner');
const { setupAutoUpdate } = require('./lib/updater');
const { createAppShell } = require('./lib/appShell');

let mainWindow;
let updater = null;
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
    },
  });

  rendererReady = false;
  mainWindow.loadFile('renderer/index.html');
  // Any full navigation (to a web page or back) reloads the renderer; it says
  // it's ready again via take-pending-open.
  mainWindow.webContents.on('did-navigate', () => { rendererReady = false; });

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

const shellUi = createAppShell({
  app, BrowserWindow, Menu, dialog, shell,
  getWindow: () => mainWindow,
  getUpdater: () => updater,
});

// ---- Files handed over by the OS ("Open with", double-click, drop on icon) ----
// Windows/Linux pass the path on the command line; macOS sends an 'open-file'
// event instead. A path waits in pendingOpenPath until the renderer is up and
// asks for it (take-pending-open), or is pushed live if it already is.
let pendingOpenPath = null;
let rendererReady = false;

function fileFromArgv(argv, cwd = process.cwd()) {
  // Packaged: [exe, ...args]. Dev (`electron .`): [electron, '.', ...args].
  const args = argv.slice(app.isPackaged ? 1 : 2);
  for (const a of args) {
    if (!a || a.startsWith('-')) continue; // Chromium/Electron switches
    try {
      const p = path.resolve(cwd, a);
      if (fs.statSync(p).isFile()) return p;
    } catch { /* not a path */ }
  }
  return null;
}

function requestOpen(filePath) {
  if (!filePath) return;
  pendingOpenPath = filePath;
  if (!app.isReady()) return; // picked up once the window loads
  if (!mainWindow || mainWindow.isDestroyed()) { createWindow(); return; }
  if (mainWindow.isMinimized()) mainWindow.restore();
  mainWindow.focus();
  if (/^https?:/i.test(mainWindow.webContents.getURL())) {
    // Showing a web page: go back to the app; it takes the pending file on load.
    mainWindow.loadFile('renderer/index.html');
  } else if (rendererReady) {
    pendingOpenPath = null;
    mainWindow.webContents.send('open-path', filePath);
  }
}

if (!app.requestSingleInstanceLock()) {
  // Another LumaDesk is running; it receives our argv via 'second-instance'.
  app.quit();
} else {
  app.on('second-instance', (_e, argv, workingDirectory) => {
    const file = fileFromArgv(argv, workingDirectory);
    if (file) { requestOpen(file); return; }
    if (mainWindow && !mainWindow.isDestroyed()) {
      if (mainWindow.isMinimized()) mainWindow.restore();
      mainWindow.focus();
    }
  });

  // macOS: Finder "Open With" / double-click / drop on Dock icon. Can fire
  // before 'ready' on a cold start, so it's registered up front.
  app.on('open-file', (e, filePath) => {
    e.preventDefault();
    requestOpen(filePath);
  });

  pendingOpenPath = fileFromArgv(process.argv);

  app.whenReady().then(() => {
    shellUi.buildMenu();
    createWindow();
    updater = setupAutoUpdate({ app, dialog, shell, getWindow: () => mainWindow });
  });
}
app.on('window-all-closed', () => { if (process.platform !== 'darwin') app.quit(); });
app.on('activate', () => { if (BrowserWindow.getAllWindows().length === 0) createWindow(); });

ipcMain.handle('take-pending-open', () => {
  rendererReady = true;
  const p = pendingOpenPath;
  pendingOpenPath = null;
  return p;
});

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
  return { path: dirPath, ...scanTree(dirPath, fileExtensions) };
});

ipcMain.handle('open-file', async () => {
  // Word files can be opened one at a time here, but are not part of the folder
  // filter, so they never clutter a folder tree.
  const exts = [...new Set([...fileExtensions.map(e => e.replace(/^\./, '')), 'docx'])];
  const result = await dialog.showOpenDialog(mainWindow, {
    properties: ['openFile'],
    title: 'Open File',
    filters: [
      { name: 'Documents', extensions: exts.length ? exts : ['md', 'txt'] },
      { name: 'All Files', extensions: ['*'] },
    ],
  });
  if (result.canceled || result.filePaths.length === 0) return null;
  return openSingle(result.filePaths[0]);
});

// Open a given path in single-file mode (files handed over by the OS).
ipcMain.handle('open-path', async (_event, filePath) => openSingle(filePath));

async function openSingle(filePath) {
  try {
    const doc = await loadDocument(filePath);
    // Single-file mode: no folder tree, but still watch this file for
    // live auto-refresh on save.
    currentRootDir = null;
    setupFileWatcher(filePath);
    return { path: filePath, ...doc };
  } catch (err) {
    return { error: err.message };
  }
}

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
    return await loadDocument(filePath);
  } catch (err) {
    return { error: err.message };
  }
});

ipcMain.handle('render-markdown', async (_event, markdown) => renderMarkdown(markdown));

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
    const footerHtml = slides ? '' : `  <div class="footer">Exported from LumaDesk &mdash; <a href="https://maislog.dev">maislog.dev</a></div>`;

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

ipcMain.handle('rescan-folder', async () => {
  if (!currentRootDir) return null;
  return { path: currentRootDir, ...scanTree(currentRootDir, fileExtensions) };
});

// Search the open folder by file name and file contents (see lib/fileScanner.js).
ipcMain.handle('search-folder', async (_event, options) => searchFolder(currentRootDir, options, fileExtensions));

ipcMain.handle('get-extensions', () => fileExtensions);

ipcMain.handle('set-extensions', async (_event, extensions) => {
  fileExtensions = extensions.map(e => e.startsWith('.') ? e : '.' + e).filter(Boolean);
  if (currentRootDir) {
    const scanned = scanTree(currentRootDir, fileExtensions);
    mainWindow.webContents.send('tree-changed', scanned.tree);
    return { path: currentRootDir, ...scanned };
  }
  return null;
});

function sanitizeFilename(name) {
  return name.replace(/[^a-zA-Z0-9-_ ]/g, '').substring(0, 100).trim();
}

// ---- File Watcher ----

function setupWatcher(dirPath) {
  if (watcher) watcher.close();

  watcher = chokidar.watch(dirPath, {
    ignored: (p) => p !== dirPath && skipDir(path.basename(p)),
    persistent: true,
    ignoreInitial: true,
    depth: LIMITS.maxDepth,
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
      mainWindow.webContents.send('tree-changed', scanTree(currentRootDir, fileExtensions).tree);
    }
  }, 500);
}
