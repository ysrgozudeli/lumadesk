// Application menu and the About window.
const path = require('path');
const { pathToFileURL } = require('url');
const { RELEASES_URL } = require('./updater');

const ROOT = path.join(__dirname, '..');

// getWindow() -> main BrowserWindow; getUpdater() -> { checkNow } or null.
function createAppShell({ app, BrowserWindow, Menu, dialog, shell, getWindow, getUpdater }) {
  let aboutWindow = null;

  function showAbout() {
    if (aboutWindow && !aboutWindow.isDestroyed()) { aboutWindow.focus(); return; }
    aboutWindow = new BrowserWindow({
      width: 380, height: 460, resizable: false, minimizable: false, maximizable: false,
      parent: getWindow(), modal: false, autoHideMenuBar: true, title: 'About LumaDesk', show: false,
      icon: path.join(ROOT, 'assets', 'icon.png'),
      webPreferences: { contextIsolation: true, nodeIntegration: false, sandbox: true },
    });
    aboutWindow.setMenu(null);
    const iconUrl = pathToFileURL(path.join(ROOT, 'assets', 'icon.png')).href;
    aboutWindow.loadFile(path.join(ROOT, 'renderer', 'about.html'), {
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
      { label: 'LumaDesk Website', click: () => shell.openExternal('https://maislog.dev') },
      { label: 'Release Notes', click: () => shell.openExternal(RELEASES_URL) },
      { label: 'Report an Issue', click: () => shell.openExternal('https://github.com/ysrgozudeli/lumadesk/issues') },
      { type: 'separator' },
      { label: 'Check for Updates…', click: () => {
          const updater = getUpdater();
          if (updater) updater.checkNow();
          else dialog.showMessageBox(getWindow(), { type: 'info', message: 'Updates are checked only in the installed app.' });
        } },
      { label: 'About LumaDesk', click: showAbout },
    ];
    // Items forward an action id to the renderer, which already owns the logic
    // (and the disabled states) for every command. Accelerators are display-only
    // (registerAccelerator:false) because the renderer handles those keys itself.
    const act = (label, action, accelerator) => ({
      label, accelerator, registerAccelerator: false,
      click: () => { const win = getWindow(); if (win) win.webContents.send('menu-action', action); },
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
        act('Refresh Document', 'refresh', 'F5'),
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

  return { showAbout, buildMenu };
}

module.exports = { createAppShell };
