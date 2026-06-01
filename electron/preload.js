const { contextBridge, ipcRenderer } = require('electron')

contextBridge.exposeInMainWorld('scribe', {
  // Data persistence
  loadData: () => ipcRenderer.invoke('data:load'),
  saveData: (data) => ipcRenderer.invoke('data:save', data),

  // API key management
  getApiKey: () => ipcRenderer.invoke('api:getKey'),
  saveApiKey: (key) => ipcRenderer.invoke('api:saveKey', key),

  // Non-streaming API call
  apiChat: (payload) => ipcRenderer.invoke('api:chat', payload),

  // Streaming API call — returns a promise that resolves with full text.
  // Chunks are delivered via onStreamChunk, done via onStreamDone.
  apiChatStream: (payload) => ipcRenderer.invoke('api:chatStream', payload),
  onStreamChunk: (cb) => {
    ipcRenderer.on('api:streamChunk', (_e, chunk) => cb(chunk))
  },
  onStreamDone: (cb) => {
    ipcRenderer.once('api:streamDone', (_e, full) => cb(full))
  },
  onStreamError: (cb) => {
    ipcRenderer.once('api:streamError', (_e, msg) => cb(msg || "unknown error"))
  },
  removeStreamListeners: () => {
    ipcRenderer.removeAllListeners('api:streamChunk')
    ipcRenderer.removeAllListeners('api:streamDone')
    ipcRenderer.removeAllListeners('api:streamError')
  },

  // docx export — pass ArrayBuffer from docx library
  exportDocx: (buffer, defaultName) => ipcRenderer.invoke('export:docx', { buffer, defaultName }),

  // docx import — opens a native file dialog, returns { cancelled } or { fileName, bytes }
  importDocx: () => ipcRenderer.invoke('import:openDocx'),

  // Open ~/Documents/Scribe/ in Finder/Explorer
  openDataFolder: () => ipcRenderer.invoke('app:openDataFolder'),

  // Backup restore — list available daily backups and restore one
  listBackups: () => ipcRenderer.invoke('backup:list'),
  restoreBackup: (fileName) => ipcRenderer.invoke('backup:restore', fileName),

  // Menu-triggered actions (main → renderer)
  onMenuFind:   (cb) => ipcRenderer.on('menu:find',   () => cb()),
  onMenuExport: (cb) => ipcRenderer.on('menu:export', () => cb()),

  // Platform detection
  platform: process.platform,
})
