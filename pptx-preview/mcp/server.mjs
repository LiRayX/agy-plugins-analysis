import crypto from 'node:crypto';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { execFile } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import { registerAppTool, registerAppResource, RESOURCE_MIME_TYPE } from '@modelcontextprotocol/ext-apps/server';
import * as z from 'zod';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const APP_URI = 'ui://pptx-preview/app.html';
const APP_HTML_PATH = path.join(__dirname, 'dist', 'app.html');
const PARSER_PATH = path.join(__dirname, 'pptx_parser.py');

const dataDirArg = process.argv.find((a) => a.startsWith('--data_dir='));
const DATA_DIR = dataDirArg ? dataDirArg.slice('--data_dir='.length) : path.join(os.tmpdir(), 'antigravity-pptx-preview-mcp');
const CACHE_ROOT = path.join(DATA_DIR, 'cache');
const UPLOAD_ROOT = path.join(CACHE_ROOT, 'uploads');

fs.mkdirSync(CACHE_ROOT, { recursive: true });
fs.mkdirSync(UPLOAD_ROOT, { recursive: true });

const MIME_MAP = {
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.gif': 'image/gif',
  '.webp': 'image/webp',
  '.svg': 'image/svg+xml',
  '.bmp': 'image/bmp',
  '.ico': 'image/x-icon',
  '.tif': 'image/tiff',
  '.tiff': 'image/tiff',
};

const SKIP_DIRS = new Set([
  '.git', 'node_modules', '__pycache__', '.venv', 'venv', 'dist', 'build',
  '.next', '.cache', '.tox', 'target', '.idea', '.vscode', 'CMakeFiles',
]);

function findExecutable(candidates) {
  for (const c of candidates) {
    if (c.includes('/')) {
      if (fs.existsSync(c)) return c;
    } else {
      const pathDirs = (process.env.PATH || '').split(path.delimiter);
      for (const d of pathDirs) {
        const full = path.join(d, c);
        if (fs.existsSync(full)) return full;
      }
    }
  }
  return null;
}

const PYTHON_BIN = findExecutable(['/usr/bin/python3', 'python3', 'python']) || 'python3';
const SOFFICE_BIN = findExecutable(['soffice', 'libreoffice', '/usr/bin/soffice', '/usr/bin/libreoffice', '/snap/bin/libreoffice']);
const PDFTOPPM_BIN = findExecutable(['pdftoppm', '/usr/bin/pdftoppm']);
const HAS_LIBREOFFICE = Boolean(SOFFICE_BIN && PDFTOPPM_BIN);

const WIN_CMD = '/mnt/c/Windows/System32/cmd.exe';
const WIN_POWERSHELL = '/mnt/c/Windows/System32/WindowsPowerShell/v1.0/powershell.exe';
const WIN_EXPLORER = '/mnt/c/Windows/explorer.exe';

function detectWindowsHost() {
  if (!fs.existsSync(WIN_POWERSHELL) || !fs.existsSync('/mnt/c/Users')) {
    return { available: false };
  }
  const skip = new Set(['All Users', 'Default', 'Default User', 'Public', 'desktop.ini']);
  let winUser = '';
  try {
    const entries = fs.readdirSync('/mnt/c/Users', { withFileTypes: true });
    for (const ent of entries) {
      if (!ent.isDirectory() || skip.has(ent.name)) continue;
      if (fs.existsSync(path.join('/mnt/c/Users', ent.name, 'Downloads'))) {
        winUser = ent.name;
        break;
      }
    }
  } catch {}
  if (!winUser) return { available: false };
  return {
    available: true,
    winUser,
    wslProfile: `/mnt/c/Users/${winUser}`,
    winProfile: `C:\\Users\\${winUser}`,
  };
}

const WIN_HOST = detectWindowsHost();

const deckCache = new Map();
const loCache = new Map();
const deckSources = new Map(); // key -> { filePath, filename }

function execFileAsync(file, args, options = {}) {
  return new Promise((resolve, reject) => {
    execFile(file, args, { maxBuffer: 64 * 1024 * 1024, timeout: 90000, ...options }, (err, stdout, stderr) => {
      if (err) {
        reject(new Error(`${err.message}${stderr ? `\n${stderr}` : ''}`));
      } else {
        resolve({ stdout, stderr });
      }
    });
  });
}

function runPowerShellUtf8(scriptText) {
  const encoded = Buffer.from(scriptText, 'utf16le').toString('base64');
  return new Promise((resolve, reject) => {
    const child = execFile(
      WIN_POWERSHELL,
      ['-NoProfile', '-NonInteractive', '-STA', '-EncodedCommand', encoded],
      { timeout: 25000, maxBuffer: 4 * 1024 * 1024 },
      (err, stdout, stderr) => {
        if (err) reject(new Error(`${err.message}${stderr ? `\n${stderr}` : ''}`));
        else resolve({ stdout, stderr });
      }
    );
    child.stdin?.end();
  });
}

function psSingleQuote(str) {
  return "'" + String(str).replace(/'/g, "''") + "'";
}

function wslPathToWindows(wslPath) {
  const m = wslPath.match(/^\/mnt\/([a-zA-Z])\/(.*)$/);
  if (m) {
    return `${m[1].toUpperCase()}:\\${m[2].replace(/\//g, '\\')}`;
  }
  return wslPath;
}

function uriToFsPath(uri) {
  if (!uri || typeof uri !== 'string') return '';
  const trimmed = uri.trim();
  if (trimmed.startsWith('file://')) {
    try {
      return fileURLToPath(trimmed);
    } catch {
      return decodeURIComponent(trimmed.replace(/^file:\/\//, ''));
    }
  }
  return trimmed;
}

function makeCacheKey(filePath, st) {
  return crypto
    .createHash('sha1')
    .update(`${filePath}|${st.size}|${st.mtimeMs}`)
    .digest('hex')
    .slice(0, 20);
}

async function parseDeckNative(filePath, displayFilename = null) {
  const st = fs.statSync(filePath);
  const key = makeCacheKey(filePath, st);
  const finalName = displayFilename || path.basename(filePath);
  deckSources.set(key, { filePath, filename: finalName });
  if (deckCache.has(key)) {
    const cached = deckCache.get(key);
    return { ...cached, filename: finalName, hasWindowsHost: WIN_HOST.available, winUser: WIN_HOST.winUser || '' };
  }
  const mediaDir = path.join(CACHE_ROOT, key, 'media');
  fs.mkdirSync(mediaDir, { recursive: true });
  const { stdout } = await execFileAsync(PYTHON_BIN, [PARSER_PATH, filePath, mediaDir]);
  const parsed = JSON.parse(stdout);
  const entry = {
    key,
    path: filePath,
    size: st.size,
    mtimeMs: st.mtimeMs,
    ...parsed,
    filename: finalName,
    hasWindowsHost: WIN_HOST.available,
    winUser: WIN_HOST.winUser || '',
  };
  if (deckCache.size >= 12) {
    const oldest = deckCache.keys().next().value;
    deckCache.delete(oldest);
  }
  deckCache.set(key, entry);
  return entry;
}

async function renderDeckLibreOffice(filePath) {
  if (!HAS_LIBREOFFICE) {
    throw new Error('LibreOffice (soffice) or pdftoppm is not installed.');
  }
  const st = fs.statSync(filePath);
  const key = makeCacheKey(filePath, st);
  if (loCache.has(key)) {
    return loCache.get(key);
  }
  const outDir = path.join(CACHE_ROOT, key, 'lo');
  fs.mkdirSync(outDir, { recursive: true });
  const profileDir = path.join(CACHE_ROOT, 'lo-profile');
  fs.mkdirSync(profileDir, { recursive: true });

  await execFileAsync(SOFFICE_BIN, [
    `-env:UserInstallation=file://${profileDir}`,
    '--headless',
    '--convert-to', 'pdf',
    '--outdir', outDir,
    filePath,
  ], { timeout: 120000 });

  const pdfFiles = fs.readdirSync(outDir).filter((f) => f.toLowerCase().endsWith('.pdf'));
  if (!pdfFiles.length) throw new Error('LibreOffice did not produce a PDF file.');
  const pdfPath = path.join(outDir, pdfFiles[0]);
  await execFileAsync(PDFTOPPM_BIN, ['-png', '-r', '150', pdfPath, path.join(outDir, 'slide')], { timeout: 120000 });

  const pngs = fs
    .readdirSync(outDir)
    .filter((f) => /^slide-\d+\.png$/i.test(f))
    .sort((a, b) => parseInt(a.match(/\d+/)?.[0] || '0', 10) - parseInt(b.match(/\d+/)?.[0] || '0', 10));

  const entry = { key, pngs };
  loCache.set(key, entry);
  return entry;
}

function scanPptxFiles(roots, maxDepth = 5, maxFiles = 150) {
  const results = [];
  const seen = new Set();

  function walk(dir, rootDir, depth) {
    if (depth > maxDepth || results.length >= maxFiles) return;
    let entries;
    try {
      entries = fs.readdirSync(dir, { withFileTypes: true });
    } catch {
      return;
    }
    for (const ent of entries) {
      if (results.length >= maxFiles) break;
      if (ent.name.startsWith('~$')) continue;
      const full = path.join(dir, ent.name);
      if (ent.isDirectory()) {
        if (SKIP_DIRS.has(ent.name)) continue;
        walk(full, rootDir, depth + 1);
      } else if (ent.isFile() && ent.name.toLowerCase().endsWith('.pptx')) {
        let real = full;
        try { real = fs.realpathSync(full); } catch {}
        if (seen.has(real)) continue;
        seen.add(real);
        try {
          const st = fs.statSync(full);
          results.push({
            path: full,
            name: ent.name,
            relPath: path.relative(rootDir, full) || ent.name,
            size: st.size,
            mtimeMs: st.mtimeMs,
          });
        } catch {}
      }
    }
  }

  for (const r of roots) {
    const dir = uriToFsPath(r);
    if (!dir) continue;
    try {
      if (fs.statSync(dir).isDirectory()) walk(dir, dir, 0);
    } catch {}
  }

  results.sort((a, b) => b.mtimeMs - a.mtimeMs);
  return results;
}

function readAppHtml() {
  return fs.readFileSync(APP_HTML_PATH, 'utf-8');
}

const server = new McpServer({
  name: 'pptx-preview',
  version: '1.1.0',
});

// 1. UI HTML resource
registerAppResource(
  server,
  'PPTX Preview App',
  APP_URI,
  {
    mimeType: RESOURCE_MIME_TYPE,
    description: 'Interactive PowerPoint (.pptx) viewer for Antigravity 2.0',
    _meta: {
      ui: {
        prefersBorder: false,
      },
    },
  },
  async () => ({
    contents: [
      {
        uri: APP_URI,
        mimeType: RESOURCE_MIME_TYPE,
        text: readAppHtml(),
        _meta: {
          ui: {
            prefersBorder: false,
          },
        },
      },
    ],
  })
);

// 2. Host-invoked default custom file viewer for .pptx (hidden from model)
registerAppTool(
  server,
  'open_pptx_file',
  {
    title: 'PPTX Preview',
    description: 'Default file viewer for .pptx presentations in Antigravity.',
    inputSchema: z.object({
      file: z.object({
        name: z.string(),
        resourceUri: z.string(),
      }).passthrough().optional(),
    }).passthrough(),
    _meta: {
      ui: {
        resourceUri: APP_URI,
      },
      'com.google.antigravity/ui': {
        entrypoints: [
          {
            type: 'file',
            title: 'PPTX Preview',
            extensions: ['.pptx'],
          },
        ],
      },
    },
  },
  async ({ file }) => {
    return {
      content: [
        {
          type: 'text',
          text: file ? `Opened ${file.name} in PPTX Preview.` : 'PPTX Preview ready.',
        },
      ],
      structuredContent: {
        kind: 'file',
        file: file || null,
        hasLibreOffice: HAS_LIBREOFFICE,
      },
    };
  }
);

// 3. Model-callable & left-sidebar global launcher (no aux_pane to avoid duplicate tab alongside file viewer)
registerAppTool(
  server,
  'preview_pptx',
  {
    title: 'PPTX Preview',
    description: 'Read a local PowerPoint (.pptx) outline or launch the full-page PPTX Preview browser from the sidebar. For normal <10 MiB files, prefer linking [name.pptx](file:///...) so Antigravity opens it in a single file-viewer tab without creating a duplicate PPTX Preview tab.',
    inputSchema: z.object({
      path: z.string().optional().describe('Absolute path to a local .pptx file'),
      slide: z.number().int().min(1).optional().describe('1-based slide index to jump to'),
    }),
    _meta: {
      ui: {
        resourceUri: APP_URI,
      },
      'com.google.antigravity/ui': {
        entrypoints: [
          { type: 'global', title: 'PPTX Preview' },
        ],
      },
    },
  },
  async ({ path: inputPath, slide }) => {
    const filePath = uriToFsPath(inputPath || '');
    if (!filePath) {
      return {
        content: [{ type: 'text', text: 'Opened PPTX Preview panel. Select a .pptx file from the workspace or drop one to preview.' }],
        structuredContent: {
          kind: 'launcher',
          cwd: process.cwd(),
          hasLibreOffice: HAS_LIBREOFFICE,
        },
      };
    }
    if (!fs.existsSync(filePath)) {
      return {
        isError: true,
        content: [{ type: 'text', text: `PPTX file not found: ${filePath}` }],
        structuredContent: { kind: 'error', error: `File not found: ${filePath}` },
      };
    }
    if (!filePath.toLowerCase().endsWith('.pptx')) {
      return {
        isError: true,
        content: [{ type: 'text', text: `Not a .pptx file: ${filePath}` }],
        structuredContent: { kind: 'error', error: 'Only .pptx files are supported.' },
      };
    }

    const deck = await parseDeckNative(filePath);
    const outline = deck.slides
      .slice(0, 30)
      .map((s) => `${s.index}. ${s.title}`)
      .join('\n');

    return {
      content: [
        {
          type: 'text',
          text: `Opened ${deck.filename} (${deck.slideCount} slides) in PPTX Preview side panel.\n\nSlide titles:\n${outline}`,
        },
      ],
      structuredContent: {
        kind: 'path',
        path: filePath,
        filename: deck.filename,
        slideCount: deck.slideCount,
        targetSlide: slide || 1,
        hasLibreOffice: HAS_LIBREOFFICE,
      },
    };
  }
);

// 4. App-only helper: parse a base64 .pptx blob (from antigravity-file:// or drag-and-drop)
registerAppTool(
  server,
  'parse_pptx_blob',
  {
    title: 'Parse PPTX Blob',
    description: 'App-only tool to parse base64-encoded .pptx bytes into slide JSON.',
    inputSchema: z.object({
      filename: z.string(),
      dataBase64: z.string(),
      mode: z.enum(['native', 'libreoffice']).optional(),
    }),
    _meta: {
      ui: { visibility: ['app'] },
    },
  },
  async ({ filename, dataBase64, mode }) => {
    const safeName = path.basename(filename || 'deck.pptx');
    const buf = Buffer.from(dataBase64 || '', 'base64');
    if (!buf.length) {
      return { isError: true, content: [{ type: 'text', text: 'Empty PPTX payload.' }] };
    }
    const hash = crypto.createHash('sha1').update(buf).digest('hex').slice(0, 16);
    const savePath = path.join(UPLOAD_ROOT, `${hash}_${safeName}`);
    if (!fs.existsSync(savePath)) {
      fs.writeFileSync(savePath, buf);
    }
    const deck = await parseDeckNative(savePath, safeName);
    let loImages = null;
    let loError = null;
    if (mode === 'libreoffice') {
      try {
        const lo = await renderDeckLibreOffice(savePath);
        loImages = lo.pngs;
      } catch (err) {
        loError = err.message;
      }
    }
    return {
      content: [{ type: 'text', text: `Parsed ${safeName} (${deck.slideCount} slides)` }],
      structuredContent: {
        ...deck,
        sourceKind: 'blob',
        renderMode: loImages ? 'libreoffice' : 'native',
        loImages,
        loError,
        hasLibreOffice: HAS_LIBREOFFICE,
      },
    };
  }
);

// 5. App-only helper: open a local .pptx file by path
registerAppTool(
  server,
  'open_pptx_path',
  {
    title: 'Open PPTX Path',
    description: 'App-only tool to parse a local .pptx file path into slide JSON.',
    inputSchema: z.object({
      path: z.string(),
      mode: z.enum(['native', 'libreoffice']).optional(),
    }),
    _meta: {
      ui: { visibility: ['app'] },
    },
  },
  async ({ path: inputPath, mode }) => {
    const filePath = uriToFsPath(inputPath);
    if (!filePath || !fs.existsSync(filePath)) {
      return { isError: true, content: [{ type: 'text', text: `File not found: ${filePath}` }] };
    }
    const deck = await parseDeckNative(filePath);
    let loImages = null;
    let loError = null;
    if (mode === 'libreoffice') {
      try {
        const lo = await renderDeckLibreOffice(filePath);
        loImages = lo.pngs;
      } catch (err) {
        loError = err.message;
      }
    }
    return {
      content: [{ type: 'text', text: `Parsed ${deck.filename} (${deck.slideCount} slides)` }],
      structuredContent: {
        ...deck,
        sourceKind: 'path',
        renderMode: loImages ? 'libreoffice' : 'native',
        loImages,
        loError,
        hasLibreOffice: HAS_LIBREOFFICE,
      },
    };
  }
);

// 6. App-only helper: fetch extracted media or LibreOffice PNG as data URI
registerAppTool(
  server,
  'get_pptx_media',
  {
    title: 'Get PPTX Media',
    description: 'App-only tool to fetch an extracted image or rendered PNG as a data URL.',
    inputSchema: z.object({
      key: z.string(),
      file: z.string(),
      kind: z.enum(['media', 'lo']).optional(),
    }),
    _meta: {
      ui: { visibility: ['app'] },
    },
  },
  async ({ key, file, kind }) => {
    const safeKey = key.replace(/[^a-zA-Z0-9_-]/g, '');
    const safeKind = kind === 'lo' ? 'lo' : 'media';
    const safeFile = path.basename(file || '');
    const target = path.join(CACHE_ROOT, safeKey, safeKind, safeFile);
    if (!safeKey || !safeFile || !fs.existsSync(target)) {
      return { isError: true, content: [{ type: 'text', text: 'Media not found' }] };
    }
    const ext = path.extname(safeFile).toLowerCase();
    const mime = MIME_MAP[ext] || 'application/octet-stream';
    const b64 = fs.readFileSync(target).toString('base64');
    return {
      content: [{ type: 'text', text: `media:${safeFile}` }],
      structuredContent: {
        dataUrl: `data:${mime};base64,${b64}`,
        mimeType: mime,
      },
    };
  }
);

// 7. App-only helper: scan directories for .pptx files
registerAppTool(
  server,
  'scan_pptx_files',
  {
    title: 'Scan PPTX Files',
    description: 'App-only tool to scan workspace or specified directories for .pptx files.',
    inputSchema: z.object({
      roots: z.array(z.string()).optional(),
    }),
    _meta: {
      ui: { visibility: ['app'] },
    },
  },
  async ({ roots }) => {
    const dirs = roots && roots.length ? roots : [process.cwd()];
    const files = scanPptxFiles(dirs);
    return {
      content: [{ type: 'text', text: `Found ${files.length} .pptx files` }],
      structuredContent: { files, scannedRoots: dirs },
    };
  }
);

// 8. App-only helper: check mtime/size for live auto-reload
registerAppTool(
  server,
  'stat_pptx',
  {
    title: 'Stat PPTX File',
    description: 'App-only tool to check whether a local .pptx file changed on disk.',
    inputSchema: z.object({
      path: z.string(),
    }),
    _meta: {
      ui: { visibility: ['app'] },
    },
  },
  async ({ path: inputPath }) => {
    const filePath = uriToFsPath(inputPath);
    if (!filePath || !fs.existsSync(filePath)) {
      return {
        content: [{ type: 'text', text: 'missing' }],
        structuredContent: { exists: false },
      };
    }
    const st = fs.statSync(filePath);
    return {
      content: [{ type: 'text', text: 'ok' }],
      structuredContent: { exists: true, size: st.size, mtimeMs: st.mtimeMs },
    };
  }
);

// 9. App-only helper: copy to Windows clipboard (CF_HDROP) or save to Windows Downloads/Desktop/Explorer
registerAppTool(
  server,
  'export_pptx_to_windows',
  {
    title: 'Export PPTX to Windows Host',
    description: 'App-only tool to copy the current .pptx to the Windows clipboard as a file drop object, save to Windows Downloads/Desktop, or reveal in Windows Explorer.',
    inputSchema: z.object({
      key: z.string(),
      action: z.enum(['copy_clipboard', 'save_downloads', 'save_desktop', 'reveal_downloads']),
    }),
    _meta: {
      ui: { visibility: ['app'] },
    },
  },
  async ({ key, action }) => {
    if (!WIN_HOST.available) {
      return { isError: true, content: [{ type: 'text', text: 'Windows host (/mnt/c) is not available in this environment.' }] };
    }
    const src = deckSources.get(key);
    if (!src || !fs.existsSync(src.filePath)) {
      return { isError: true, content: [{ type: 'text', text: 'PPTX source file not found in session cache. Please reload the deck.' }] };
    }
    const safeName = path.basename(src.filename || 'presentation.pptx').replace(/[<>:"/\\|?*\x00-\x1f]/g, '_');

    if (action === 'copy_clipboard') {
      const stageDir = path.join(WIN_HOST.wslProfile, 'AppData', 'Local', 'Temp', 'antigravity-pptx-clipboard');
      fs.mkdirSync(stageDir, { recursive: true });
      const destWsl = path.join(stageDir, safeName);
      fs.copyFileSync(src.filePath, destWsl);
      const destWin = wslPathToWindows(destWsl);
      await runPowerShellUtf8(
        `Add-Type -AssemblyName System.Windows.Forms\n` +
        `$sc = New-Object System.Collections.Specialized.StringCollection\n` +
        `[void]$sc.Add(${psSingleQuote(destWin)})\n` +
        `[System.Windows.Forms.Clipboard]::SetFileDropList($sc)\n`
      );
      return {
        content: [{ type: 'text', text: `Copied ${safeName} to Windows clipboard` }],
        structuredContent: { ok: true, action, winPath: destWin, filename: safeName },
      };
    }

    const subDir = action === 'save_desktop' ? 'Desktop' : 'Downloads';
    const targetDir = path.join(WIN_HOST.wslProfile, subDir);
    fs.mkdirSync(targetDir, { recursive: true });
    const destWsl = path.join(targetDir, safeName);
    fs.copyFileSync(src.filePath, destWsl);
    const destWin = wslPathToWindows(destWsl);

    if (action === 'reveal_downloads' && fs.existsSync(WIN_EXPLORER)) {
      await runPowerShellUtf8(`Start-Process explorer.exe -ArgumentList @('/select,' + ${psSingleQuote(destWin)})`);
    }

    return {
      content: [{ type: 'text', text: `Saved ${safeName} to ${destWin}` }],
      structuredContent: { ok: true, action, winPath: destWin, filename: safeName },
    };
  }
);

// 10. App-only helper: return raw .pptx base64 blob for browser/host download
registerAppTool(
  server,
  'get_pptx_file_blob',
  {
    title: 'Get PPTX File Blob',
    description: 'App-only tool to fetch the raw .pptx binary as base64 for download.',
    inputSchema: z.object({
      key: z.string(),
    }),
    _meta: {
      ui: { visibility: ['app'] },
    },
  },
  async ({ key }) => {
    const src = deckSources.get(key);
    if (!src || !fs.existsSync(src.filePath)) {
      return { isError: true, content: [{ type: 'text', text: 'PPTX source file not found.' }] };
    }
    const b64 = fs.readFileSync(src.filePath).toString('base64');
    return {
      content: [{ type: 'text', text: `blob:${src.filename}` }],
      structuredContent: {
        filename: src.filename,
        mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
        dataBase64: b64,
      },
    };
  }
);

const transport = new StdioServerTransport();
await server.connect(transport);
