// Auto update (GitHub Releases via electron-updater).
// Installed builds download in the background and offer a restart. The portable
// .exe can't replace itself, so it only points the user at the release page.
const RELEASES_URL = 'https://github.com/ysrgozudeli/lumadesk/releases';

// Returns { checkNow } where checkNow() runs a user-initiated check, or null
// when updates are not available (unpackaged/dev builds).
function setupAutoUpdate({ app, dialog, shell, getWindow }) {
  if (!app.isPackaged) return null;
  const { autoUpdater } = require('electron-updater');
  const portable = !!process.env.PORTABLE_EXECUTABLE_FILE;
  autoUpdater.autoDownload = !portable;
  autoUpdater.autoInstallOnAppQuit = !portable;
  autoUpdater.on('error', (err) => console.error('Auto-update error:', err && err.message));
  autoUpdater.on('update-available', (info) => {
    if (!portable) return;
    dialog.showMessageBox(getWindow(), {
      type: 'info', buttons: ['Download', 'Later'], defaultId: 0, cancelId: 1,
      message: `LumaDesk ${info.version} is available`,
      detail: 'The portable version cannot update itself. Download the new version?',
    }).then((r) => {
      if (r.response === 0) shell.openExternal(`${RELEASES_URL}/latest`);
    });
  });
  autoUpdater.on('update-downloaded', (info) => {
    dialog.showMessageBox(getWindow(), {
      type: 'info', buttons: ['Restart now', 'Later'], defaultId: 0, cancelId: 1,
      message: `LumaDesk ${info.version} is ready to install`,
      detail: 'Restart to update, or it will install the next time you close the app.',
    }).then((r) => { if (r.response === 0) autoUpdater.quitAndInstall(); });
  });
  autoUpdater.checkForUpdates().catch((e) => console.error('Update check failed:', e.message));

  return {
    checkNow() {
      autoUpdater.once('update-not-available', () => dialog.showMessageBox(getWindow(), {
        type: 'info', message: 'You are up to date', detail: `LumaDesk ${app.getVersion()} is the latest version.` }));
      autoUpdater.once('error', (err) => dialog.showMessageBox(getWindow(), {
        type: 'warning', message: 'Could not check for updates', detail: String((err && err.message) || err) }));
      autoUpdater.checkForUpdates().catch(() => {});
    },
  };
}

module.exports = { setupAutoUpdate, RELEASES_URL };
