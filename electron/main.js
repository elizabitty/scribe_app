const { app, BrowserWindow, ipcMain, dialog, shell, Menu } = require('electron')
const path = require('path')
const fs = require('fs')
const os = require('os')

const isDev = process.env.NODE_ENV === 'development' || !app.isPackaged

// ── Data file location ──────────────────────────────────────────────────────
// Stored in ~/Documents/Scribe/ so it's easy to find and back up
function getDataDir() {
  const docsDir = path.join(os.homedir(), 'Documents', 'Scribe')
  if (!fs.existsSync(docsDir)) fs.mkdirSync(docsDir, { recursive: true })
  return docsDir
}

function getDataFilePath() {
  return path.join(getDataDir(), 'manuscripts.json')
}

// ── Menu ────────────────────────────────────────────────────────────────────
function buildMenu() {
  const isMac = process.platform === 'darwin'

  const template = [
    // ── macOS app menu ───────────────────────────────────────────────────────
    ...(isMac ? [{
      label: app.name,
      submenu: [
        { role: 'about' },
        { type: 'separator' },
        { role: 'services' },
        { type: 'separator' },
        { role: 'hide' },
        { role: 'hideOthers' },
        { role: 'unhide' },
        { type: 'separator' },
        { role: 'quit' },
      ],
    }] : []),

    // ── File ─────────────────────────────────────────────────────────────────
    {
      label: 'File',
      submenu: [
        {
          label: 'Export Draft as Word (.docx)',
          accelerator: 'CmdOrCtrl+Shift+E',
          click: () => mainWindow?.webContents.send('menu:export'),
        },
        { type: 'separator' },
        isMac ? { role: 'close' } : { role: 'quit' },
      ],
    },

    // ── Edit ─────────────────────────────────────────────────────────────────
    // Roles wire standard OS shortcuts (Cmd+Z, Cmd+A, Cmd+C, etc.) to the
    // focused element — required for text fields to work correctly in Electron.
    {
      label: 'Edit',
      submenu: [
        { role: 'undo' },
        { role: 'redo' },
        { type: 'separator' },
        { role: 'cut' },
        { role: 'copy' },
        { role: 'paste' },
        ...(isMac
          ? [{ role: 'pasteAndMatchStyle' }, { role: 'delete' }, { role: 'selectAll' }]
          : [{ role: 'delete' }, { type: 'separator' }, { role: 'selectAll' }]
        ),
        { type: 'separator' },
        {
          label: 'Find & Replace',
          accelerator: 'CmdOrCtrl+F',
          click: () => mainWindow?.webContents.send('menu:find'),
        },
      ],
    },

    // ── View ─────────────────────────────────────────────────────────────────
    {
      label: 'View',
      submenu: [
        ...(isDev
          ? [{ role: 'reload' }, { role: 'forceReload' }, { type: 'separator' }]
          : []
        ),
        {
          label: 'Toggle Developer Tools',
          accelerator: 'CmdOrCtrl+Alt+I',
          click: () => mainWindow?.webContents.toggleDevTools(),
        },
        { type: 'separator' },
        { role: 'resetZoom' },
        { role: 'zoomIn' },
        { role: 'zoomOut' },
        { type: 'separator' },
        { role: 'togglefullscreen' },
      ],
    },

    // ── Window ───────────────────────────────────────────────────────────────
    {
      label: 'Window',
      submenu: [
        { role: 'minimize' },
        { role: 'zoom' },
        ...(isMac
          ? [{ type: 'separator' }, { role: 'front' }, { type: 'separator' }, { role: 'window' }]
          : [{ role: 'close' }]
        ),
      ],
    },
  ]

  Menu.setApplicationMenu(Menu.buildFromTemplate(template))
}

// ── Window ──────────────────────────────────────────────────────────────────
let mainWindow

function createWindow() {
  mainWindow = new BrowserWindow({
    width: 1400,
    height: 900,
    minWidth: 800,
    minHeight: 600,
    titleBarStyle: process.platform === 'darwin' ? 'hiddenInset' : 'default',
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false,
      spellcheck: true,
    },
    backgroundColor: '#1a1917',
    show: false,
  })

  if (isDev) {
    mainWindow.loadURL('http://localhost:5173')
    mainWindow.webContents.openDevTools({ mode: 'detach' })
  } else {
    mainWindow.loadFile(path.join(__dirname, '../dist/index.html'))
  }

  mainWindow.once('ready-to-show', () => mainWindow.show())
}

app.whenReady().then(() => {
  buildMenu()
  createWindow()
  app.on('activate', () => {
    if (BrowserWindow.getAllWindows().length === 0) createWindow()
  })
})

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') app.quit()
})

// ── IPC: data persistence ────────────────────────────────────────────────────
// The manuscript JSON is the single source of truth for the user's work, so
// writes are atomic (temp file + fsync + rename) and a rolling set of daily
// backups is kept so a corrupt or lost main file can be recovered.
function getBackupDir() {
  const dir = path.join(getDataDir(), 'backups')
  if (!fs.existsSync(dir)) fs.mkdirSync(dir, { recursive: true })
  return dir
}

function backupFiles() {
  try {
    return fs.readdirSync(getBackupDir())
      .filter((f) => /^manuscripts-\d{4}-\d{2}-\d{2}\.json$/.test(f))
      .sort() // ISO date prefix → chronological order
  } catch {
    return []
  }
}

function pruneBackups(keep = 10) {
  try {
    const dir = getBackupDir()
    const files = backupFiles()
    while (files.length > keep) {
      const oldest = files.shift()
      fs.unlinkSync(path.join(dir, oldest))
    }
  } catch { /* best-effort */ }
}

// Best-effort daily snapshot — overwrites today's backup so it holds the day's
// latest state. Never throws; a backup failure must not break the primary save.
function writeDailyBackup(json) {
  try {
    const d = new Date()
    const day = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`
    fs.writeFileSync(path.join(getBackupDir(), `manuscripts-${day}.json`), json, 'utf8')
    pruneBackups(10)
  } catch { /* best-effort */ }
}

ipcMain.handle('data:load', () => {
  const filePath = getDataFilePath()
  // 1. Primary file.
  if (fs.existsSync(filePath)) {
    try {
      return JSON.parse(fs.readFileSync(filePath, 'utf8'))
    } catch {
      // Corrupt — fall through and recover from the newest readable backup.
    }
  }
  // 2. Recover from the most recent valid backup (newest first).
  const dir = getBackupDir()
  const files = backupFiles()
  for (let i = files.length - 1; i >= 0; i--) {
    try {
      return JSON.parse(fs.readFileSync(path.join(dir, files[i]), 'utf8'))
    } catch {
      // Try an older backup.
    }
  }
  return null
})

// List available daily backups, newest first, with light metadata for the UI.
ipcMain.handle('backup:list', () => {
  const dir = getBackupDir()
  const out = []
  for (const f of backupFiles()) {
    try {
      const full = path.join(dir, f)
      const stat = fs.statSync(full)
      let manuscripts = null
      try {
        const parsed = JSON.parse(fs.readFileSync(full, 'utf8'))
        manuscripts = Array.isArray(parsed?.manuscripts) ? parsed.manuscripts.length : null
      } catch { /* corrupt backup — still list it, count unknown */ }
      out.push({ fileName: f, day: f.replace(/^manuscripts-|\.json$/g, ''), sizeBytes: stat.size, mtimeMs: stat.mtimeMs, manuscripts })
    } catch { /* skip unreadable entry */ }
  }
  out.sort((a, b) => b.mtimeMs - a.mtimeMs)
  return out
})

// Read a chosen backup and return its parsed data. Snapshots the current state
// to a one-off "before-restore" file first so an accidental restore is reversible.
ipcMain.handle('backup:restore', (_event, fileName) => {
  if (!/^manuscripts-\d{4}-\d{2}-\d{2}\.json$/.test(fileName)) throw new Error('Invalid backup file.')
  const dir = getBackupDir()
  const full = path.join(dir, fileName)
  if (!fs.existsSync(full)) throw new Error('Backup not found.')
  const parsed = JSON.parse(fs.readFileSync(full, 'utf8')) // throws if corrupt → surfaced to UI
  try {
    const filePath = getDataFilePath()
    if (fs.existsSync(filePath)) fs.copyFileSync(filePath, path.join(dir, 'manuscripts-before-restore.json'))
  } catch { /* best-effort safety snapshot */ }
  return parsed
})

ipcMain.handle('data:save', (_event, data) => {
  const filePath = getDataFilePath()
  const tmpPath = filePath + '.tmp'
  const json = JSON.stringify(data) // compact: about a third smaller than indented, and written twice per save
  // Atomic write: fully write + flush the temp file, then rename over the real
  // file. rename(2) is atomic on the same volume, so a crash mid-write can never
  // leave a half-written manuscripts.json.
  const fd = fs.openSync(tmpPath, 'w')
  try {
    fs.writeFileSync(fd, json, 'utf8')
    fs.fsyncSync(fd)
  } finally {
    fs.closeSync(fd)
  }
  fs.renameSync(tmpPath, filePath)
  // Secondary daily backup (best-effort; never blocks the save).
  writeDailyBackup(json)
  return true
})

// ── IPC: Anthropic API proxy (keeps key out of renderer) ────────────────────
ipcMain.handle('api:getKey', () => {
  // Key is stored in ~/Documents/Scribe/api-key.txt
  // Users paste their key there; never hardcoded
  const keyFile = path.join(getDataDir(), 'api-key.txt')
  if (!fs.existsSync(keyFile)) return null
  return fs.readFileSync(keyFile, 'utf8').trim()
})

ipcMain.handle('api:saveKey', (_event, key) => {
  const keyFile = path.join(getDataDir(), 'api-key.txt')
  fs.writeFileSync(keyFile, key.trim(), 'utf8')
  return true
})

ipcMain.handle('api:chat', async (_event, { messages, model, max_tokens, stream }) => {
  const keyFile = path.join(getDataDir(), 'api-key.txt')
  if (!fs.existsSync(keyFile)) throw new Error('NO_API_KEY')
  const apiKey = fs.readFileSync(keyFile, 'utf8').trim()
  if (!apiKey) throw new Error('NO_API_KEY')

  const { net } = require('electron')
  const request = net.request({
    method: 'POST',
    url: 'https://api.anthropic.com/v1/messages',
  })
  request.setHeader('Content-Type', 'application/json')
  request.setHeader('x-api-key', apiKey)
  request.setHeader('anthropic-version', '2023-06-01')

  return new Promise((resolve, reject) => {
    let body = ''
    request.on('response', (response) => {
      response.on('data', (chunk) => { body += chunk.toString() })
      response.on('end', () => {
        try {
          const parsed = JSON.parse(body)
          if (response.statusCode !== 200) {
            reject(new Error(`API ${response.statusCode}: ${parsed?.error?.message || body}`))
          } else {
            resolve(parsed)
          }
        } catch { reject(new Error(`Failed to parse API response (status ${response.statusCode})`)) }
      })
    })
    request.on('error', reject)
    request.write(JSON.stringify({ model, max_tokens, messages, stream: false }))
    request.end()
  })
})

// Streaming version — sends chunks back via webContents
ipcMain.handle('api:chatStream', async (event, { messages, model, max_tokens }) => {
  const keyFile = path.join(getDataDir(), 'api-key.txt')
  if (!fs.existsSync(keyFile)) throw new Error('NO_API_KEY')
  const apiKey = fs.readFileSync(keyFile, 'utf8').trim()
  if (!apiKey) throw new Error('NO_API_KEY')

  const { net } = require('electron')
  const request = net.request({
    method: 'POST',
    url: 'https://api.anthropic.com/v1/messages',
  })
  request.setHeader('Content-Type', 'application/json')
  request.setHeader('x-api-key', apiKey)
  request.setHeader('anthropic-version', '2023-06-01')

  return new Promise((resolve, reject) => {
    let buffer = ''
    let rawBody = ''   // accumulates full body for error reporting
    let fullText = ''
    request.on('response', (response) => {
      response.on('data', (chunk) => {
        const str = chunk.toString()
        rawBody += str
        buffer += str
        const lines = buffer.split('\n')
        buffer = lines.pop()
        for (const line of lines) {
          if (!line.startsWith('data: ')) continue
          const raw = line.slice(6).trim()
          if (raw === '[DONE]') continue
          try {
            const evt = JSON.parse(raw)
            if (evt.type === 'content_block_delta' && evt.delta?.type === 'text_delta') {
              fullText += evt.delta.text
              event.sender.send('api:streamChunk', evt.delta.text)
            }
          } catch {}
        }
      })
      response.on('end', () => {
        if (response.statusCode !== 200) {
          // Non-200: parse error body and send as stream error
          let errMsg = `API error ${response.statusCode}`
          try {
            const parsed = JSON.parse(rawBody)
            errMsg = `API ${response.statusCode}: ${parsed?.error?.message || rawBody}`
          } catch {}
          event.sender.send('api:streamError', errMsg)
          reject(new Error(errMsg))
        } else {
          event.sender.send('api:streamDone', fullText)
          resolve(fullText)
        }
      })
    })
    request.on('error', (err) => {
      event.sender.send('api:streamError', err.message)
      reject(err)
    })
    request.write(JSON.stringify({ model, max_tokens, messages, stream: true }))
    request.end()
  })
})

// ── IPC: docx export ─────────────────────────────────────────────────────────
ipcMain.handle('export:docx', async (_event, { buffer, defaultName }) => {
  const { filePath } = await dialog.showSaveDialog(mainWindow, {
    defaultPath: path.join(os.homedir(), 'Documents', defaultName),
    filters: [{ name: 'Word Document', extensions: ['docx'] }],
  })
  if (!filePath) return { cancelled: true }
  fs.writeFileSync(filePath, Buffer.from(buffer))
  shell.showItemInFolder(filePath)
  return { saved: true, filePath }
})

// ── IPC: docx import (native open dialog → return raw bytes) ─────────────────
ipcMain.handle('import:openDocx', async () => {
  const { canceled, filePaths } = await dialog.showOpenDialog(mainWindow, {
    title: 'Import manuscript',
    defaultPath: path.join(os.homedir(), 'Documents'),
    properties: ['openFile'],
    filters: [{ name: 'Word Document', extensions: ['docx'] }],
  })
  if (canceled || !filePaths?.length) return { cancelled: true }
  const filePath = filePaths[0]
  const buf = fs.readFileSync(filePath)
  return {
    cancelled: false,
    fileName: path.basename(filePath),
    // plain array of bytes — structured-clone safe across the IPC boundary
    bytes: Array.from(new Uint8Array(buf)),
  }
})

// ── IPC: open data folder ────────────────────────────────────────────────────
ipcMain.handle('app:openDataFolder', () => {
  shell.openPath(getDataDir())
})
