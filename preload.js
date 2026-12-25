const { contextBridge, ipcRenderer } = require('electron');

contextBridge.exposeInMainWorld('lumadesk', {
  openFolder: () => ipcRenderer.invoke('open-folder'),
  openFile: () => ipcRenderer.invoke('open-file'),
  openPath: (filePath) => ipcRenderer.invoke('open-path', filePath),
  takePendingOpen: () => ipcRenderer.invoke('take-pending-open'),
  readFile: (filePath) => ipcRenderer.invoke('read-file', filePath),
  writeFile: (filePath, content) => ipcRenderer.invoke('write-file', { path: filePath, content }),
  renderMarkdown: (markdown) => ipcRenderer.invoke('render-markdown', markdown),
  readImage: (base, src) => ipcRenderer.invoke('read-image', { base, src }),
  rescanFolder: () => ipcRenderer.invoke('rescan-folder'),
  getExtensions: () => ipcRenderer.invoke('get-extensions'),
  setExtensions: (exts) => ipcRenderer.invoke('set-extensions', exts),
  searchFolder: (query) => ipcRenderer.invoke('search-folder', query),

  exportWordWithImages: (options) => ipcRenderer.invoke('export-word-with-images', options),
  exportPdf: (options) => ipcRenderer.invoke('export-pdf', options),
  savePptx: (options) => ipcRenderer.invoke('save-pptx', options),
  showInFolder: (filePath) => ipcRenderer.invoke('show-in-folder', filePath),
  openExternal: (url) => ipcRenderer.invoke('open-external', url),
  resolveLink: (base, href) => ipcRenderer.invoke('resolve-link', { base, href }),

  // Events from main process
  onFileChanged: (callback) => ipcRenderer.on('file-changed', (_e, filePath) => callback(filePath)),
  onMenuAction: (callback) => ipcRenderer.on('menu-action', (_e, action) => callback(action)),
  onTreeChanged: (callback) => ipcRenderer.on('tree-changed', (_e, tree) => callback(tree)),
  onOpenPath: (callback) => ipcRenderer.on('open-path', (_e, filePath) => callback(filePath)),
});
