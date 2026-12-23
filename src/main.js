"use strict";

const {
  app,
  BrowserWindow,
  Tray,
  Menu,
  globalShortcut,
  ipcMain,
  desktopCapturer,
  screen,
  dialog,
  shell,
  nativeImage,
  systemPreferences,
} = require("electron");
const path = require("node:path");
const fs = require("node:fs");
const fsp = fs.promises;
const util = require("node:util");
const crypto = require("node:crypto");
const { execFile } = require("node:child_process");
const JSZip = require("jszip");
const { appendEntry, DocxError, pngSize } = require("./lib/docx");

const APP_NAME = "灵感大王";
const APP_VERSION = "0.1.2";
const ASSETS = path.join(__dirname, "..", "assets");
const TEMPLATE_PATH = path.join(ASSETS, "template.docx");
const DEBUG = process.argv.includes("--linggan-debug") || !!process.env.LINGGAN_DEBUG;
const DEFAULT_HOTKEYS = { capture: "Control+Shift+Alt+S", text: "Control+Shift+Alt+T" };
const PENDING_POLL_MS = 2200;
const TOAST_WIDTH = 660;
const TOAST_HEIGHT = 92;

app.setName(APP_NAME);
// 所有数据都放在本机用户目录，不联网、不上传
// 默认固定在用户数据目录；自动化测试可用环境变量切换，避免碰到真实记录或单实例锁。
const USER_DATA = process.env.LINGGAN_USER_DATA_DIR
  ? path.resolve(process.env.LINGGAN_USER_DATA_DIR)
  : path.join(app.getPath("appData"), APP_NAME);
app.setPath("userData", USER_DATA);
const PENDING_DIR = path.join(USER_DATA, "pending");
const BACKUP_DIR = path.join(USER_DATA, "backups");
const LOG_DIR = path.join(USER_DATA, "logs");
const LOG_FILE = path.join(LOG_DIR, "main.log");
const SETTINGS_FILE = path.join(USER_DATA, "settings.json");

let settings = null;
let settingsWin = null;
let overlayWin = null;
let textWin = null;
let toastWin = null;
let toastTimer = null;
let toastClickAction = null;
let lastToastAt = 0;
let lastToastPayload = "";
let tray = null;
let session = null;
let isQuitting = false;
let trayRefreshInFlight = false;
let pendingCount = 0;
let queueStatus = { state: "idle", message: "", error: null, updatedAt: Date.now() };
let flushing = false;
let flushAgain = false;
let pollTimer = null;
let hotkeyError = null;
let lastSettings = null;
let clipboardHotkeyNoticeShown = false;
const overlayReadyWaiters = new Map();

const gotLock = app.requestSingleInstanceLock();
if (!gotLock) {
  app.quit();
}

function ensureDirs() {
  for (const dir of [USER_DATA, PENDING_DIR, BACKUP_DIR, LOG_DIR]) {
    fs.mkdirSync(dir, { recursive: true });
  }
}

function log(...args) {
  const line = `[${new Date().toISOString()}] ${util.format(...args)}`;
  try {
    ensureDirs();
    fs.appendFileSync(LOG_FILE, line + "\n");
  } catch {}
  if (DEBUG) console.error(line);
}

function sleep(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

function defaultTargetPath() {
  return path.join(app.getPath("documents"), "灵感大王", "灵感与问题记录.docx");
}

function defaultSettings() {
  return {
    version: 1,
    hotkeys: { ...DEFAULT_HOTKEYS },
    targetPath: defaultTargetPath(),
    targetInitialized: false,
    lastType: "bug",
    lastLocation: "",
    autoLaunch: false,
    recent: [],
    createdAt: new Date().toISOString(),
  };
}

function loadSettings() {
  ensureDirs();
  let loaded = null;
  if (fs.existsSync(SETTINGS_FILE)) {
    try {
      loaded = JSON.parse(fs.readFileSync(SETTINGS_FILE, "utf8"));
    } catch (err) {
      log("settings.json 无法解析，使用默认配置:", err.message);
      try {
        fs.renameSync(SETTINGS_FILE, `${SETTINGS_FILE}.broken-${Date.now()}`);
      } catch {}
    }
  }
  const base = defaultSettings();
  if (loaded && typeof loaded === "object") {
    for (const key of ["targetPath", "lastType", "lastLocation", "createdAt"]) {
      if (typeof loaded[key] === "string") base[key] = loaded[key];
    }
    if (typeof loaded.targetInitialized === "boolean") base.targetInitialized = loaded.targetInitialized;
    if (typeof loaded.autoLaunch === "boolean") base.autoLaunch = loaded.autoLaunch;
    if (Array.isArray(loaded.recent)) base.recent = loaded.recent.filter((r) => r && typeof r === "object").slice(0, 20);
    if (loaded.hotkeys && typeof loaded.hotkeys === "object") {
      for (const k of ["capture", "text"]) {
        if (typeof loaded.hotkeys[k] === "string" && validateAccelerator(loaded.hotkeys[k]).ok) {
          base.hotkeys[k] = loaded.hotkeys[k];
        }
      }
    }
  }
  if (!base.targetPath) base.targetPath = defaultTargetPath();
  if (base.lastType !== "idea") base.lastType = "bug";
  return base;
}

let pendingSave = Promise.resolve();
function saveSettings() {
  const snapshot = JSON.stringify(settings, null, 2);
  pendingSave = pendingSave
    .catch(() => {})
    .then(async () => {
      const tmp = path.join(USER_DATA, `.settings-${process.pid}-${Date.now()}.tmp`);
      try {
        await fsp.writeFile(tmp, snapshot, "utf8");
        await fsp.rename(tmp, SETTINGS_FILE);
      } catch (err) {
        log("保存设置失败:", err.message);
        try {
          await fsp.unlink(tmp);
        } catch {}
      }
    });
  return pendingSave;
}

// ---------------------------------------------------------------------------
// 快捷键校验 / 注册
// ---------------------------------------------------------------------------

function validateAccelerator(acc) {
  if (typeof acc !== "string") return { ok: false, error: "快捷键格式无效" };
  const parts = acc.split("+").map((s) => s.trim()).filter(Boolean);
  if (parts.length < 2) return { ok: false, error: "请至少按一个修饰键（Ctrl / Alt / Shift / ⌘）再加一个键" };
  const mods = new Set();
  const allowedMods = { Control: "Control", Alt: "Alt", Shift: "Shift", Command: "Command", Super: "Super", Meta: "Command" };
  let key = null;
  for (const part of parts) {
    if (allowedMods[part]) {
      mods.add(allowedMods[part]);
    } else if (key === null) {
      key = part;
    } else {
      return { ok: false, error: "组合键里只能有一个主键" };
    }
  }
  if (mods.size === 0) return { ok: false, error: "请至少按一个修饰键（Ctrl / Alt / Shift / ⌘）再加一个键" };
  if (!key) return { ok: false, error: "还需要一个主键（A–Z / 0–9 / F1–F24）" };
  const validKey = /^[A-Z]$/.test(key) || /^[0-9]$/.test(key) || /^F([1-9]|1[0-9]|2[0-4])$/.test(key);
  if (!validKey) return { ok: false, error: "主键只支持 A–Z、0–9 或 F1–F24" };
  const order = ["Command", "Control", "Alt", "Shift"];
  const normalized = [...order.filter((m) => mods.has(m)), ...(mods.has("Super") ? ["Super"] : []), key].join("+");
  if (normalized === "Control+Shift+Alt+S" && acc !== normalized) {
    // 保持原顺序对 Electron 也能识别，但统一拼写
  }
  return { ok: true, accelerator: normalized };
}

function prettyAccelerator(acc) {
  if (!acc) return "";
  const mac = process.platform === "darwin";
  const map = mac
    ? { Control: "⌃", Alt: "⌥", Shift: "⇧", Command: "⌘", Super: "⌘" }
    : { Control: "Ctrl", Alt: "Alt", Shift: "Shift", Command: "Win", Super: "Win" };
  const parts = acc.split("+");
  const key = parts[parts.length - 1];
  const mods = parts.slice(0, -1).map((m) => map[m] || m);
  return mac ? mods.join("") + key : [...mods, key].join("+");
}

function registerHotkeys(newHotkeys) {
  globalShortcut.unregisterAll();
  const results = {};
  try {
    results.capture = globalShortcut.register(newHotkeys.capture, () => {
      openSession("capture", { fromSettings: false, reopenSettings: false }).catch((err) => log("capture hotkey error", err));
    });
    results.text = globalShortcut.register(newHotkeys.text, () => {
      openSession("text", { fromSettings: false, reopenSettings: false }).catch((err) => log("text hotkey error", err));
    });
  } catch (err) {
    log("registerHotkeys error", err);
    results.error = err.message;
  }
  if (results.capture && results.text) {
    hotkeyError = null;
    return { ok: true };
  }
  // 回滚到上一组可用的快捷键
  globalShortcut.unregisterAll();
  if (lastSettings) {
    try {
      globalShortcut.register(lastSettings.capture, () => openSession("capture", { fromSettings: false, reopenSettings: false }).catch((e) => log(e)));
      globalShortcut.register(lastSettings.text, () => openSession("text", { fromSettings: false, reopenSettings: false }).catch((e) => log(e)));
    } catch {}
  }
  const which = [];
  if (!results.capture) which.push(prettyAccelerator(newHotkeys.capture));
  if (!results.text) which.push(prettyAccelerator(newHotkeys.text));
  hotkeyError = `快捷键 ${which.join("、")} 已被其他程序占用，请换一组组合键。`;
  return { ok: false, error: hotkeyError };
}

// ---------------------------------------------------------------------------
// 状态广播 / 托盘
// ---------------------------------------------------------------------------

function publicState() {
  const targetExists = !!settings && fs.existsSync(settings.targetPath);
  let screenPermission = "granted";
  if (process.platform === "darwin") {
    try {
      screenPermission = systemPreferences.getMediaAccessStatus("screen");
    } catch {
      screenPermission = "not-determined";
    }
  }
  return {
    appName: APP_NAME,
    version: APP_VERSION,
    platform: process.platform,
    hotkeys: { ...settings.hotkeys },
    hotkeyError,
    targetPath: settings.targetPath,
    targetName: path.basename(settings.targetPath),
    targetDir: path.dirname(settings.targetPath),
    targetExists,
    targetInitialized: settings.targetInitialized,
    pendingCount,
    queue: { ...queueStatus },
    lastLocation: settings.lastLocation,
    lastType: settings.lastType,
    autoLaunch: settings.autoLaunch,
    recent: settings.recent.slice(0, 5),
    userData: USER_DATA,
    logPath: LOG_FILE,
    isPackaged: app.isPackaged,
    screenPermission,
  };
}

function sendTo(win, channel, payload) {
  if (!win || win.isDestroyed()) return;
  try {
    win.webContents.send(channel, payload);
  } catch {}
}

function broadcastState() {
  const state = publicState();
  sendTo(settingsWin, "state:update", state);
  sendTo(overlayWin, "overlay:state", state);
  sendTo(textWin, "overlay:state", state);
  updateTray();
}

function queueSummary() {
  const q = queueStatus;
  if (q.state === "writing") return `正在写入 ${pendingCount} 条…`;
  if (q.state === "waiting-lock") return `待写入 ${pendingCount} 条 · 等文档关闭后自动保存`;
  if (q.state === "error") return `写入暂停 · ${pendingCount} 条待写`;
  if (pendingCount > 0) return `待写入 ${pendingCount} 条`;
  return `已就绪 · ${path.basename(settings.targetPath)}`;
}

function buildTrayMenu() {
  if (!tray) return;
  const items = [
    { label: `${APP_NAME}  ·  本地记录`, enabled: false },
    { label: queueSummary(), enabled: false },
    { type: "separator" },
    {
      label: `框选记录问题    ${prettyAccelerator(settings.hotkeys.capture)}`,
      click: () => openSession("capture", { fromSettings: false, reopenSettings: false }).catch((e) => log(e)),
    },
    {
      label: `纯文字记灵感    ${prettyAccelerator(settings.hotkeys.text)}`,
      click: () => openSession("text", { fromSettings: false, reopenSettings: false }).catch((e) => log(e)),
    },
    { type: "separator" },
    { label: "打开记录文档", click: () => openTargetDocument() },
    { label: "设置…", click: () => showSettings() },
  ];
  if (pendingCount > 0) {
    items.push({ label: `待写入 ${pendingCount} 条 · 查看状态`, click: () => showSettings("queue") });
  }
  items.push({ type: "separator" }, { label: "退出灵感大王", click: () => quitApp() });
  tray.setContextMenu(Menu.buildFromTemplate(items));
  tray.setToolTip(`${APP_NAME} · ${queueSummary()}`);
}

function updateTray() {
  if (!settings) return;
  try {
    buildTrayMenu();
  } catch (err) {
    log("updateTray error", err.message);
  }
}

function createTray() {
  let image;
  if (process.platform === "darwin") {
    const p1 = path.join(ASSETS, "trayTemplate.png");
    const p2 = path.join(ASSETS, "trayTemplate@2x.png");
    image = nativeImage.createFromPath(p1);
    try {
      const hi = nativeImage.createFromPath(p2);
      if (!hi.isEmpty()) image.addRepresentation({ scaleFactor: 2, buffer: hi.toPNG() });
    } catch {}
    image.setTemplateImage(true);
  } else {
    image = nativeImage.createFromPath(path.join(ASSETS, "tray.png")).resize({ width: 20, height: 20 });
  }
  tray = new Tray(image);
  tray.setToolTip(APP_NAME);
  tray.on("click", () => {
    if (process.platform !== "darwin") showSettings();
  });
  tray.on("double-click", () => showSettings());
  buildTrayMenu();
}

function quitApp() {
  isQuitting = true;
  app.quit();
}

// ---------------------------------------------------------------------------
// 设置窗口
// ---------------------------------------------------------------------------

function createSettingsWindow() {
  settingsWin = new BrowserWindow({
    title: "灵感大王 · 设置",
    width: 1000,
    height: 900,
    minWidth: 760,
    minHeight: 600,
    backgroundColor: "#F5F0E7",
    show: false,
    icon: path.join(ASSETS, process.platform === "win32" ? "icon.ico" : "icon.png"),
    titleBarStyle: process.platform === "darwin" ? "hiddenInset" : "default",
    webPreferences: {
      preload: path.join(__dirname, "preload-settings.js"),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: false,
      spellcheck: false,
    },
  });
  settingsWin.setMenuBarVisibility(false);
  settingsWin.loadFile(path.join(__dirname, "settings.html"));
  settingsWin.once("ready-to-show", () => {
    settingsWin.show();
    sendTo(settingsWin, "state:update", publicState());
  });
  settingsWin.webContents.on("console-message", (event, level, message, line, sourceId) => {
    // Electron 45: 新签名是 (event, levelOrDetails...)，兼容两种
    const msg = typeof level === "object" && level && level.message ? level.message : message;
    if (msg) log("[settings console]", msg);
  });
  settingsWin.webContents.setWindowOpenHandler(() => ({ action: "deny" }));
  settingsWin.webContents.on("will-navigate", (e) => e.preventDefault());
  settingsWin.on("close", (e) => {
    if (!isQuitting) {
      e.preventDefault();
      settingsWin.hide();
      if (process.platform === "darwin" && app.dock) app.dock.hide();
    }
  });
  settingsWin.on("closed", () => {
    settingsWin = null;
  });
}

function showSettings(section) {
  if (!settingsWin || settingsWin.isDestroyed()) createSettingsWindow();
  if (process.platform === "darwin" && app.dock) app.dock.show();
  app.focus({ steal: true });
  settingsWin.show();
  settingsWin.focus();
  sendTo(settingsWin, "state:update", publicState());
  if (section) sendTo(settingsWin, "settings:section", section);
}

// ---------------------------------------------------------------------------
// 写入队列
// ---------------------------------------------------------------------------

async function refillPendingCount() {
  try {
    const names = await fsp.readdir(PENDING_DIR);
    pendingCount = names.filter((n) => n.endsWith(".json")).length;
  } catch {
    pendingCount = 0;
  }
  return pendingCount;
}

function setQueueStatus(next) {
  queueStatus = { ...queueStatus, ...next, updatedAt: Date.now() };
  broadcastState();
}

async function readPendingRecords() {
  let names;
  try {
    names = (await fsp.readdir(PENDING_DIR)).filter((n) => n.endsWith(".json"));
  } catch (err) {
    if (err.code === "ENOENT") return [];
    throw err;
  }
  const records = [];
  for (const name of names) {
    const file = path.join(PENDING_DIR, name);
    try {
      const raw = await fsp.readFile(file, "utf8");
      const rec = JSON.parse(raw);
      if (!rec || typeof rec.id !== "string" || !/^[a-f0-9]{8,32}$/.test(rec.id)) {
        throw new Error("bad record id");
      }
      rec._file = file;
      records.push(rec);
    } catch (err) {
      const e = new DocxError(
        "PENDING_CORRUPT",
        "本机有一条待写记录无法读取。请打开数据目录查看；其他记录不受影响。",
        err
      );
      e.pendingFile = file;
      throw e;
    }
  }
  records.sort((a, b) => String(a.createdAt).localeCompare(String(b.createdAt)) || a.id.localeCompare(b.id));
  return records;
}

async function writeDurableFile(file, data) {
  const handle = await fsp.open(file, "w");
  try {
    await handle.writeFile(data);
    await handle.sync();
  } finally {
    await handle.close();
  }
}

async function discardPendingRecord(rec) {
  try {
    await fsp.unlink(rec._file || path.join(PENDING_DIR, `${rec.id}.json`));
  } catch (err) {
    if (err.code !== "ENOENT") throw err;
  }
  if (rec.imageFile) {
    try {
      await fsp.unlink(path.join(PENDING_DIR, rec.imageFile));
    } catch (err) {
      if (err.code !== "ENOENT") log("删除已写入截图失败:", err.message);
    }
  }
}

/**
 * 第一步：将记录立刻写入本机待写队列（先保证不丢），然后关闭浮层。
 */
async function enqueueEntry(payload, opts = {}) {
  if (!payload || typeof payload !== "object") throw new DocxError("INVALID_ENTRY", "没有收到记录内容。");
  const type = payload.type === "idea" ? "idea" : payload.type === "bug" ? "bug" : null;
  if (!type) throw new DocxError("INVALID_ENTRY", "记录类型必须是「问题」或「灵感」。");
  let note = typeof payload.note === "string" ? payload.note.replace(/\r\n?/g, "\n") : "";
  note = note.replace(/\s+$/g, "");
  if (note.length > 20000) throw new DocxError("INVALID_ENTRY", "说明太长了（最多 20000 字）。");
  let location = typeof payload.location === "string" ? payload.location.replace(/\s+/g, " ").trim() : "";
  if (location.length > 300) location = location.slice(0, 300);
  if (type === "idea" && !note.trim()) throw new DocxError("INVALID_ENTRY", "灵感需要写一句说明。");
  if (opts.textOnly && !note.trim()) throw new DocxError("INVALID_ENTRY", "还没有写内容，写一句再保存。");

  const id = crypto.randomBytes(8).toString("hex");
  const createdAt = new Date().toISOString();
  const record = {
    id,
    type,
    note,
    location,
    createdAt,
    appVersion: APP_VERSION,
    targetPath: settings.targetPath,
    hasImage: false,
  };

  await fsp.mkdir(PENDING_DIR, { recursive: true });
  if (payload.imageDataUrl) {
    if (typeof payload.imageDataUrl !== "string" || payload.imageDataUrl.length > 90 * 1024 * 1024) {
      throw new DocxError("INVALID_IMAGE", "截图过大，无法保存。请缩小框选范围再试。");
    }
    const m = /^data:image\/png;base64,([A-Za-z0-9+/=\s]+)$/.exec(payload.imageDataUrl);
    if (!m) throw new DocxError("INVALID_IMAGE", "截图格式无效，无法保存。");
    const png = Buffer.from(m[1], "base64");
    pngSize(png); // 校验签名与尺寸
    const imageFile = `${id}.png`;
    const imgPath = path.join(PENDING_DIR, imageFile);
    await writeDurableFile(imgPath, png);
    record.hasImage = true;
    record.imageFile = imageFile;
  }

  // 先图片后记录：记录 JSON 落盘即视为“已记下”
  const recPath = path.join(PENDING_DIR, `${id}.json`);
  const tmpPath = path.join(PENDING_DIR, `.${id}.json.tmp`);
  await writeDurableFile(tmpPath, JSON.stringify(record, null, 2));
  await fsp.rename(tmpPath, recPath);

  settings.lastLocation = location;
  const snippet = (note.trim().split("\n")[0] || (record.hasImage ? "（仅截图）" : "")).slice(0, 64);
  settings.recent = [
    { id, type, snippet, createdAt, targetName: path.basename(settings.targetPath) },
    ...settings.recent.filter((r) => r.id !== id),
  ].slice(0, 20);
  await saveSettings();
  await refillPendingCount();
  log("enqueued", id, type, record.hasImage ? "有截图" : "无截图");
  return record;
}

async function chooseTargetDocument(mode) {
  const currentDir = path.dirname(settings.targetPath);
  // 从全屏框选浮层里打开系统对话框时不要挂在隐藏的设置窗上，否则对话框可能看不见。
  const activeOverlay = session && session.win && !session.win.isDestroyed();
  const owner = activeOverlay ? undefined : settingsWin && !settingsWin.isDestroyed() && settingsWin.isVisible() ? settingsWin : undefined;
  let result;
  if (mode === "new") {
    result = await dialog.showSaveDialog(owner, {
      title: "新建一份灵感与问题记录文档",
      defaultPath: path.join(currentDir || app.getPath("documents"), "灵感与问题记录.docx"),
      buttonLabel: "用这份文档",
      filters: [{ name: "Word 文档", extensions: ["docx"] }],
      properties: ["createDirectory", "showOverwriteConfirmation"],
    });
    if (result.canceled || !result.filePath) return { ok: false, cancelled: true };
    let file = result.filePath;
    if (path.extname(file).toLowerCase() !== ".docx") file += ".docx";
    try {
      await fsp.mkdir(path.dirname(file), { recursive: true });
      if (fs.existsSync(file)) {
        // 用户明确选择了已有文件：按已有文档追加，不覆盖
        const valid = await validateDocxFile(file);
        if (!valid.ok) {
          await dialog.showMessageBox(owner, { type: "error", title: "无法使用这份文档", message: valid.message });
          return { ok: false, error: valid.message };
        }
      } else {
        const tpl = await fsp.readFile(TEMPLATE_PATH);
        await atomicReplaceFile(file, tpl);
      }
      await applyNewTarget(file);
      return { ok: true };
    } catch (err) {
      log("chooseTarget(new) error", err);
      return { ok: false, error: "创建或打开文档失败：" + (err.message || err) };
    }
  }
  result = await dialog.showOpenDialog(owner, {
    title: "选择要追加记录的 Word 文档",
    defaultPath: fs.existsSync(currentDir) ? currentDir : app.getPath("documents"),
    buttonLabel: "用这份文档",
    properties: ["openFile"],
    filters: [{ name: "Word 文档 (.docx)", extensions: ["docx"] }],
  });
  if (result.canceled || !result.filePaths || !result.filePaths[0]) return { ok: false, cancelled: true };
  const file = result.filePaths[0];
  const valid = await validateDocxFile(file);
  if (!valid.ok) {
    await dialog.showMessageBox(owner, {
      type: "error",
      title: "无法使用这份文档",
      message: valid.message,
      detail: "请选择正常的 .docx 文件，或点「新建一份」创建新的记录文档。",
    });
    return { ok: false, error: valid.message };
  }
  try {
    await applyNewTarget(file);
    return { ok: true };
  } catch (err) {
    log("chooseTarget(existing) error", err);
    return { ok: false, error: "切换文档失败：" + (err.message || err) };
  }
}

async function validateDocxFile(file) {
  try {
    const stat = await fsp.stat(file);
    if (!stat.isFile() || stat.size === 0) return { ok: false, message: "这个文件是空的，无法写入。" };
    if (stat.size > 300 * 1024 * 1024) return { ok: false, message: "这个文档太大了（超过 300 MB），暂不支持。" };
    const buf = await fsp.readFile(file);
    const zip = await JSZip.loadAsync(buf);
    const doc = zip.file("word/document.xml");
    const rels = zip.file("word/_rels/document.xml.rels");
    if (!doc || !rels) return { ok: false, message: "这不是一个完整的 .docx 文档（缺少正文或关系结构）。" };
    return { ok: true };
  } catch (err) {
    return {
      ok: false,
      message: "这个文件无法作为 .docx 读取。它可能已加密、已损坏，或者是旧版 .doc。请选择其他 .docx，或新建一份。",
    };
  }
}

async function applyNewTarget(newPath) {
  settings.targetPath = newPath;
  settings.targetInitialized = true;
  // 队列里的记录也跟着写到新目标，避免旧目标不可用时队列卡住
  try {
    const names = (await fsp.readdir(PENDING_DIR)).filter((n) => n.endsWith(".json"));
    for (const name of names) {
      const file = path.join(PENDING_DIR, name);
      try {
        const rec = JSON.parse(await fsp.readFile(file, "utf8"));
        rec.targetPath = newPath;
        const tmp = file + ".tmp";
        await fsp.writeFile(tmp, JSON.stringify(rec, null, 2), "utf8");
        await fsp.rename(tmp, file);
      } catch {}
    }
  } catch {}
  await saveSettings();
  queueStatus = { state: "idle", message: "", error: null, updatedAt: Date.now() };
  broadcastState();
  if (pendingCount > 0) flushQueue({ manual: true, toast: true }).catch((e) => log("flush after target change", e));
}

async function ensureTargetDocumentOnStartup() {
  try {
    const target = settings.targetPath;
    if (!fs.existsSync(target)) {
      if (!settings.targetInitialized) {
        await fsp.mkdir(path.dirname(target), { recursive: true });
        const tpl = await fsp.readFile(TEMPLATE_PATH);
        await atomicReplaceFile(target, tpl);
        settings.targetInitialized = true;
        await saveSettings();
        log("created initial document", target);
      }
    } else if (!settings.targetInitialized) {
      settings.targetInitialized = true;
      await saveSettings();
    }
  } catch (err) {
    log("ensureTargetDocumentOnStartup error", err.message);
  }
}

async function atomicReplaceFile(target, buffer) {
  const dir = path.dirname(target);
  const base = path.basename(target);
  const tmp = path.join(dir, `.${base}.linggan-${process.pid}-${Date.now()}.tmp`);
  try {
    await writeDurableFile(tmp, buffer);
    // Windows 上 Word / 杀毒软件可能短暂占住文件；重试几次再报占用。
    let lastErr;
    for (let attempt = 0; attempt < 4; attempt++) {
      try {
        await fsp.rename(tmp, target);
        return;
      } catch (err) {
        lastErr = err;
        if (!["EPERM", "EACCES", "EBUSY"].includes(err.code) || attempt === 3) break;
        await sleep(180 * (attempt + 1));
      }
    }
    if (lastErr && ["EPERM", "EACCES", "EBUSY"].includes(lastErr.code)) {
      const e = new DocxError("TARGET_LOCKED", "目标文档正被其他程序占用，稍后会自动重试。", lastErr);
      throw e;
    }
    throw lastErr;
  } finally {
    try {
      await fsp.unlink(tmp);
    } catch {}
  }
}

async function backupCurrentTarget(target) {
  try {
    await fsp.mkdir(BACKUP_DIR, { recursive: true });
    const base = path.basename(target, path.extname(target));
    const safeBase = base.replace(/[\\/:*?"<>|]/g, "_");
    const stamp = new Date().toISOString().replace(/[:.]/g, "-");
    const backupPath = path.join(BACKUP_DIR, `${safeBase}.${stamp}.docx`);
    await fsp.copyFile(target, backupPath);
    const all = (await fsp.readdir(BACKUP_DIR))
      .filter((n) => n.startsWith(`${safeBase}.`) && n.endsWith(".docx"))
      .map((n) => ({ n, t: fs.statSync(path.join(BACKUP_DIR, n)).mtimeMs }))
      .sort((a, b) => b.t - a.t);
    for (const old of all.slice(3)) {
      try {
        await fsp.unlink(path.join(BACKUP_DIR, old.n));
      } catch {}
    }
  } catch (err) {
    // 备份失败不应阻止写入（原文档仍会原子替换）；只做记录。
    log("backup warning:", err.message);
  }
}

function execFilePromise(file, args, opts) {
  return new Promise((resolve) => {
    execFile(file, args, opts, (error, stdout, stderr) => {
      resolve({ error, stdout: stdout || "", stderr: stderr || "" });
    });
  });
}

/** 探测文档是否正被 Word / WPS 占用：锁文件 + 打开句柄。 */
async function isDocumentLocked(target) {
  if (!fs.existsSync(target)) return false;
  const dir = path.dirname(target);
  const base = path.basename(target);
  try {
    const entries = await fsp.readdir(dir);
    const lowerEntries = entries.map((n) => n.toLowerCase());
    const possible = new Set(
      [`~$${base}`, `~$${base.slice(2)}`, `.~lock.${base}#`].map((n) => n.toLowerCase())
    );
    for (const n of lowerEntries) {
      if (possible.has(n)) return true;
    }
    // WPS / LibreOffice 的锁文件：. ~lock.<filename>#
    for (const n of entries) {
      if (n.startsWith(".~lock.") && n.endsWith("#") && n.toLowerCase().includes(base.toLowerCase())) return true;
    }
  } catch {}

  if (process.platform === "darwin" || process.platform === "linux") {
    const bin = process.platform === "darwin" ? "/usr/sbin/lsof" : "/usr/bin/lsof";
    if (fs.existsSync(bin)) {
      const res = await execFilePromise(bin, ["-t", "--", target], { timeout: 2500, maxBuffer: 1024 * 1024 });
      if (res.stdout && res.stdout.trim()) {
        log("document is open in another process:", res.stdout.trim().split(/\s+/).join(","));
        return true;
      }
      // lsof 退出码 1 = 没有进程打开它；超时/其他错误则保守地认为未检测到
      return false;
    }
    return false;
  }
  if (process.platform === "win32") {
    const script =
      "try { $fs=[System.IO.File]::Open($args[0],[System.IO.FileMode]::Open,[System.IO.FileAccess]::ReadWrite,[System.IO.FileShare]::None); $fs.Close(); exit 0 } catch { exit 1 }";
    const res = await execFilePromise(
      "powershell.exe",
      ["-NoProfile", "-NonInteractive", "-WindowStyle", "Hidden", "-Command", script, target],
      { timeout: 4500, windowsHide: true }
    );
    if (res.error) {
      if (res.error.code === 1) return true;
      // PowerShell 不可用 / 被策略限制：回退到锁文件判断
      return false;
    }
    return false;
  }
  return false;
}

async function writeRecordToCurrentTarget(rec) {
  const target = settings.targetPath;
  const ext = path.extname(target).toLowerCase();
  if (ext === ".doc") {
    throw new DocxError("TARGET_UNSUPPORTED", "不支持旧版 .doc。请在设置里选择一份 .docx，或新建一份。");
  }
  if (ext !== ".docx") {
    throw new DocxError("TARGET_UNSUPPORTED", "目标文件必须是 .docx。请点「更改」重新选择文档。");
  }
  let exists = fs.existsSync(target);
  if (!exists) {
    if (settings.targetInitialized) {
      throw new DocxError(
        "TARGET_MISSING",
        "目标文档找不到了（可能被移动、改名或删除）。请点「更改」重新选一份，记录仍在队列里。"
      );
    }
    await fsp.mkdir(path.dirname(target), { recursive: true });
  }
  if (exists && (await isDocumentLocked(target))) {
    throw new DocxError("TARGET_LOCKED", "文档正被 Word / WPS 打开，关闭后会自动写入。");
  }
  let base;
  if (exists) {
    const stat = await fsp.stat(target);
    if (!stat.isFile()) throw new DocxError("TARGET_UNSUPPORTED", "目标路径不是文件。请重新选择文档。");
    base = await fsp.readFile(target);
  } else {
    base = await fsp.readFile(TEMPLATE_PATH);
  }

  let image = null;
  if (rec.hasImage) {
    if (!rec.imageFile) throw new DocxError("PENDING_CORRUPT", "待写记录缺少截图信息，无法写入。请打开数据目录查看。");
    try {
      image = await fsp.readFile(path.join(PENDING_DIR, rec.imageFile));
    } catch (err) {
      throw new DocxError("PENDING_CORRUPT", "待写记录的截图文件丢失，无法写入。请打开数据目录查看。");
    }
  }

  let res;
  try {
    res = await appendEntry(base, {
      id: rec.id,
      type: rec.type,
      note: rec.note,
      location: rec.location,
      createdAt: rec.createdAt,
      image,
    });
  } catch (err) {
    if (err instanceof DocxError) throw err;
    log("appendEntry unexpected error", err);
    throw new DocxError("DOCX_WRITE_FAILED", "处理文档时出错，原文档未被修改。", err);
  }
  if (res.duplicate) return { duplicate: true };
  if (exists && (await isDocumentLocked(target))) {
    throw new DocxError("TARGET_LOCKED", "文档正被 Word / WPS 打开，关闭后会自动写入。");
  }
  if (exists) await backupCurrentTarget(target);
  try {
    await atomicReplaceFile(target, res.buffer);
  } catch (err) {
    if (err instanceof DocxError) throw err;
    const code = err && err.code === "ENOSPC" ? "DISK_FULL" : "WRITE_FAILED";
    const msg =
      code === "DISK_FULL"
        ? "磁盘空间不足，无法写入文档。清理空间后点「重试写入」。记录仍在本机队列里。"
        : `写入文档失败：${(err && err.message) || err}`;
    throw new DocxError(code, msg, err);
  }
  if (!exists || !settings.targetInitialized) {
    settings.targetInitialized = true;
    await saveSettings();
  }
  return { duplicate: false, number: res.number };
}

function shorten(s, max = 46) {
  const t = String(s || "").replace(/\s+/g, " ").trim();
  return t.length > max ? t.slice(0, max - 1) + "…" : t;
}

let lastFlushFeedback = { state: null, code: null, message: null };

function feedbackAfterFlush(prevState, writtenRecords, manual) {
  const st = queueStatus.state;
  const errCode = queueStatus.error ? queueStatus.error.code : null;
  if (writtenRecords.length > 0) {
    const targetName = path.basename(settings.targetPath);
    if (writtenRecords.length === 1) {
      const r = writtenRecords[0];
      const kind = r.type === "bug" ? "问题" : "灵感";
      const d = new Date(r.createdAt);
      const hh = String(d.getHours()).padStart(2, "0");
      const mm = String(d.getMinutes()).padStart(2, "0");
      const numberTag = r.recordNumber ? `No. ${String(r.recordNumber).padStart(3, "0")}  ` : "";
      showToast(`已写入「${shorten(targetName, 24)}」  ·  ${numberTag}${kind} ${hh}:${mm}`, "success", 3200, "open-doc");
    } else {
      showToast(`已写入「${shorten(targetName, 24)}」  ·  ${writtenRecords.length} 条`, "success", 3200, "open-doc");
    }
    if (st === "error") {
      // 已经写进去了一部分，剩下的暂停；稍后再提示原因，避免两条 toast 互相覆盖
      setTimeout(() => showToast("还有记录没写完，已暂存在本机。打开设置查看原因。", "error", 5000, "open-settings"), 3300);
    }
    return;
  }
  if (st === "waiting-lock" && (manual || prevState !== "waiting-lock")) {
    showToast("已记到本机，等待写入：关掉 Word / WPS 里打开的这份文档，就会自动保存。", "pending", 4600, "open-settings");
  } else if (st === "error") {
    const changed = prevState !== "error" || lastFlushFeedback.code !== errCode || lastFlushFeedback.message !== (queueStatus.error && queueStatus.error.message);
    if (manual || changed) {
      showToast("写入未完成，记录已暂存在本机。打开设置查看原因或重试。", "error", 5200, "open-settings");
    }
  }
}

async function flushQueue({ manual = false, toast = true, silentIfEmpty = true } = {}) {
  if (flushing) {
    flushAgain = true;
    return { busy: true };
  }
  flushing = true;
  const prevState = queueStatus.state;
  const written = [];
  let lastTargetName = path.basename(settings.targetPath);
  try {
    while (true) {
      if (queueStatus.state === "error" && !manual) break;
      let records;
      try {
        records = await readPendingRecords();
      } catch (err) {
        setQueueStatus({ state: "error", error: { code: err.code || "PENDING_CORRUPT", message: err.userMessage || err.message }, message: err.userMessage || err.message });
        break;
      }
      await refillPendingCount();
      if (records.length === 0) {
        if (queueStatus.state !== "idle") setQueueStatus({ state: "idle", message: "", error: null });
        else broadcastState();
        break;
      }
      setQueueStatus({ state: "writing", message: "正在写入文档…", error: null });
      const rec = records[0];
      try {
        const result = await writeRecordToCurrentTarget(rec);
        await discardPendingRecord(rec);
        written.push(result.number ? { ...rec, recordNumber: result.number } : rec);
        log(
          "written",
          rec.id,
          result.duplicate ? "(already present)" : result.number ? `ok · No. ${String(result.number).padStart(3, "0")}` : "ok"
        );
      } catch (err) {
        if (err instanceof DocxError && err.code === "TARGET_LOCKED") {
          setQueueStatus({ state: "waiting-lock", message: err.userMessage, error: null });
        } else {
          const code = err.code || "WRITE_FAILED";
          const message = err.userMessage || err.message || String(err);
          log("write failed", code, message);
          setQueueStatus({ state: "error", message, error: { code, message } });
        }
        break;
      }
      await refillPendingCount();
      if (pendingCount === 0) {
        setQueueStatus({ state: "idle", message: "", error: null });
        break;
      }
    }
    await refillPendingCount();
    if (pendingCount === 0 && queueStatus.state !== "error" && queueStatus.state !== "idle") {
      setQueueStatus({ state: "idle", message: "", error: null });
    }
  } catch (err) {
    log("flushQueue unexpected", err);
    setQueueStatus({ state: "error", error: { code: err.code || "WRITE_FAILED", message: err.userMessage || err.message || String(err) }, message: err.userMessage || err.message || String(err) });
  } finally {
    flushing = false;
    lastTargetName = path.basename(settings.targetPath);
    if (toast && (written.length > 0 || !silentIfEmpty || queueStatus.state === "waiting-lock" || queueStatus.state === "error")) {
      feedbackAfterFlush(prevState, written, manual);
    }
    lastFlushFeedback = {
      state: queueStatus.state,
      code: queueStatus.error ? queueStatus.error.code : null,
      message: queueStatus.error ? queueStatus.error.message : null,
    };
    broadcastState();
    if (flushAgain) {
      flushAgain = false;
      setTimeout(() => flushQueue({ manual: false, toast: true }).catch((e) => log("flushAgain error", e)), 50);
    }
  }
  return { written: written.length, state: queueStatus.state };
}

function startQueuePolling() {
  if (pollTimer) clearInterval(pollTimer);
  pollTimer = setInterval(() => {
    if (flushing) return;
    if (pendingCount <= 0) return;
    if (queueStatus.state === "waiting-lock" || queueStatus.state === "idle") {
      flushQueue({ manual: false, toast: true, silentIfEmpty: true }).catch((e) => log("poll flush error", e));
    }
  }, PENDING_POLL_MS);
}

// ---------------------------------------------------------------------------
// Toast
// ---------------------------------------------------------------------------

function ensureToastWindow() {
  if (toastWin && !toastWin.isDestroyed()) return toastWin;
  toastWin = new BrowserWindow({
    width: TOAST_WIDTH,
    height: TOAST_HEIGHT,
    show: false,
    frame: false,
    transparent: true,
    resizable: false,
    movable: false,
    minimizable: false,
    maximizable: false,
    fullscreenable: false,
    skipTaskbar: true,
    focusable: false,
    alwaysOnTop: true,
    hasShadow: false,
    acceptFirstMouse: true,
    backgroundColor: "#00000000",
    webPreferences: {
      preload: path.join(__dirname, "preload-toast.js"),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: false,
    },
  });
  if (process.platform === "darwin") {
    try {
      toastWin.setAlwaysOnTop(true, "floating");
      toastWin.setVisibleOnAllWorkspaces(true, { visibleOnFullScreen: true, skipTransformProcessType: true });
    } catch {}
  } else {
    toastWin.setAlwaysOnTop(true, "screen-saver");
  }
  toastWin.setIgnoreMouseEvents(false);
  toastWin.loadFile(path.join(__dirname, "toast.html"));
  toastWin.webContents.on("console-message", (event, level, message) => {
    if (message) log("[toast console]", message);
  });
  toastWin.webContents.setWindowOpenHandler(() => ({ action: "deny" }));
  toastWin.webContents.on("will-navigate", (e) => e.preventDefault());
  toastWin.on("closed", () => {
    toastWin = null;
  });
  return toastWin;
}

function hideToast() {
  if (toastTimer) {
    clearTimeout(toastTimer);
    toastTimer = null;
  }
  if (toastWin && !toastWin.isDestroyed() && toastWin.isVisible()) toastWin.hide();
}

function showToast(text, tone = "success", duration = 3000, clickAction = null) {
  const now = Date.now();
  // 防御：同一毫秒内重复的完全相同提示不叠加
  const payloadKey = `${tone}|${text}`;
  if (payloadKey === lastToastPayload && now - lastToastAt < 350) {
    if (clickAction) toastClickAction = clickAction;
    return;
  }
  lastToastPayload = payloadKey;
  lastToastAt = now;
  toastClickAction = clickAction;
  let win;
  try {
    win = ensureToastWindow();
  } catch (err) {
    log("ensureToastWindow error", err.message);
    return;
  }
  const point = screen.getCursorScreenPoint();
  const display = screen.getDisplayNearestPoint(point);
  const wa = display.workArea;
  const x = Math.round(wa.x + (wa.width - TOAST_WIDTH) / 2);
  const y = Math.round(wa.y + wa.height - TOAST_HEIGHT - 22);
  win.setBounds({ x, y, width: TOAST_WIDTH, height: TOAST_HEIGHT });
  const deliver = () => {
    if (!win || win.isDestroyed()) return;
    win.webContents.send("toast:show", {
      text,
      tone,
      key: payloadKey + "@" + now,
      clickable: !!clickAction,
      action: clickAction || null,
    });
    win.showInactive();
    if (toastTimer) clearTimeout(toastTimer);
    toastTimer = setTimeout(() => hideToast(), duration);
  };
  const send = () => {
    if (win.webContents.isLoading()) win.webContents.once("did-finish-load", () => setTimeout(deliver, 30));
    else setTimeout(deliver, 20);
  };
  send();
}

// ---------------------------------------------------------------------------
// 屏幕截图 / 浮层会话
// ---------------------------------------------------------------------------

async function getScreenCapture(display) {
  // 开发自测用：指定一张本地图片代替真实屏幕，方便在未授予录屏权限的环境下验证浮层。
  // 仅未打包运行时生效，正式安装包不会使用这个分支。
  if (process.env.LINGGAN_TEST_SCREENSHOT) {
    const fake = nativeImage.createFromPath(process.env.LINGGAN_TEST_SCREENSHOT);
    if (!fake.isEmpty()) {
      const fakeSize = fake.getSize();
      log("test screenshot", process.env.LINGGAN_TEST_SCREENSHOT, fakeSize);
      return { dataUrl: fake.toDataURL(), width: fakeSize.width, height: fakeSize.height };
    }
  }
  if (process.platform === "darwin") {
    let status = systemPreferences.getMediaAccessStatus("screen");
    log("screen permission status before:", status);
    if (status !== "granted") {
      try {
        // 第一次会弹出系统授权提示；已拒绝时不会重复弹
        if (status === "not-determined") {
          const ok = await systemPreferences.askForMediaAccess("screen").catch(() => false);
          log("askForMediaAccess(screen) =>", ok);
          status = systemPreferences.getMediaAccessStatus("screen");
        }
      } catch (err) {
        log("askForMediaAccess error", err.message);
      }
      if (status !== "granted") {
        shell.openExternal("x-apple.systempreferences:com.apple.preference.security?Privacy_ScreenCapture").catch(() => {});
        showToast("需要开启「屏幕录制」权限：在系统设置里允许「灵感大王」，然后重新按一次热键。", "error", 7000, "open-settings");
        return null;
      }
    }
  }
  const sf = display.scaleFactor || 1;
  const wanted = {
    width: Math.round(display.bounds.width * sf),
    height: Math.round(display.bounds.height * sf),
  };
  let sources = [];
  try {
    sources = await desktopCapturer.getSources({
      types: ["screen"],
      thumbnailSize: wanted,
      fetchWindowIcons: false,
    });
  } catch (err) {
    log("desktopCapturer error", err);
    showToast("拿不到屏幕画面。请检查系统是否允许「灵感大王」录制屏幕。", "error", 5500, "open-settings");
    return null;
  }
  if (!sources || sources.length === 0) {
    log("no screen sources; status:", process.platform === "darwin" ? systemPreferences.getMediaAccessStatus("screen") : "n/a");
    showToast("没有读取到屏幕画面。请确认已开启「屏幕录制」权限后再试。", "error", 6000, "open-settings");
    return null;
  }
  const allDisplays = screen.getAllDisplays();
  let source = sources.find((s) => String(s.display_id) === String(display.id));
  if (!source) {
    const idx = allDisplays.findIndex((d) => d.id === display.id);
    source = (idx >= 0 && sources[idx]) || sources[0];
    log("source matched by fallback index", idx, "sources", sources.map((s) => `${s.display_id || "?"}:${s.name}`));
  }
  const thumb = source.thumbnail;
  if (!thumb || thumb.isEmpty()) {
    showToast("读取到的屏幕画面是空的。请检查屏幕录制权限。", "error", 5500, "open-settings");
    return null;
  }
  const size = thumb.getSize();
  log("captured screen", { displayId: display.id, bounds: display.bounds, sf, wanted, got: size, sourceDisplayId: source.display_id });
  return { dataUrl: thumb.toDataURL(), width: size.width, height: size.height };
}

function createOverlayWindow(display) {
  const win = new BrowserWindow({
    x: Math.round(display.bounds.x),
    y: Math.round(display.bounds.y),
    width: Math.round(display.bounds.width),
    height: Math.round(display.bounds.height),
    frame: false,
    transparent: false,
    backgroundColor: "#0F0D0A",
    resizable: false,
    movable: false,
    minimizable: false,
    maximizable: false,
    fullscreenable: false,
    alwaysOnTop: true,
    skipTaskbar: true,
    hasShadow: false,
    acceptFirstMouse: true,
    show: false,
    enableLargerThanScreen: true,
    roundedCorners: false,
    title: "灵感大王 · 框选",
    webPreferences: {
      preload: path.join(__dirname, "preload-overlay.js"),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: false,
      spellcheck: false,
      backgroundThrottling: false,
    },
  });
  win.setMenuBarVisibility(false);
  win.setAlwaysOnTop(true, "screen-saver");
  if (process.platform === "darwin") {
    try {
      win.setVisibleOnAllWorkspaces(true, { visibleOnFullScreen: true, skipTransformProcessType: true });
    } catch {}
  }
  attachRendererLogging(win, "capture");
  win.on("closed", () => {
    if (overlayWin === win) overlayWin = null;
  });
  return win;
}

function createTextWindow(display) {
  const width = 424;
  const height = 520;
  const wa = display.workArea;
  const x = Math.round(wa.x + wa.width - width - 22);
  const y = Math.round(wa.y + Math.min(42, Math.max(12, (wa.height - height) / 2)));
  const win = new BrowserWindow({
    x,
    y,
    width,
    height,
    frame: false,
    transparent: true,
    backgroundColor: "#00000000",
    hasShadow: false,
    resizable: false,
    movable: true,
    minimizable: false,
    maximizable: false,
    fullscreenable: false,
    alwaysOnTop: true,
    skipTaskbar: true,
    acceptFirstMouse: true,
    show: false,
    title: "灵感大王 · 速记",
    webPreferences: {
      preload: path.join(__dirname, "preload-overlay.js"),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: false,
      spellcheck: false,
    },
  });
  win.setMenuBarVisibility(false);
  win.setAlwaysOnTop(true, "floating");
  if (process.platform === "darwin") {
    try {
      win.setVisibleOnAllWorkspaces(true, { visibleOnFullScreen: true, skipTransformProcessType: true });
    } catch {}
  }
  attachRendererLogging(win, "text");
  win.on("closed", () => {
    if (textWin === win) textWin = null;
  });
  return win;
}

function attachRendererLogging(win, label) {
  win.webContents.on("console-message", (event, ...args) => {
    let msg = "";
    let lvl = "";
    if (args.length === 1 && args[0] && typeof args[0] === "object" && "message" in args[0]) {
      // Electron 新版：第二个参数是 details 对象
      msg = args[0].message;
      lvl = args[0].level;
    } else {
      lvl = args[0];
      msg = args[1];
    }
    if (DEBUG || lvl === "error" || lvl === 3) log(`[${label} console:${lvl}]`, msg);
  });
  win.webContents.on("preload-error", (event, p, error) => log(`[${label}] preload error`, p, error));
  win.webContents.on("render-process-gone", (event, details) => log(`[${label}] renderer gone`, details));
  win.webContents.on("unresponsive", () => log(`[${label}] renderer unresponsive`));
  win.webContents.setWindowOpenHandler(() => ({ action: "deny" }));
  win.webContents.on("will-navigate", (e) => e.preventDefault());
}

function waitForRendererReady(win, timeoutMs = 1800) {
  return new Promise((resolve) => {
    const id = win.webContents.id;
    let done = false;
    let timer = null;
    const finish = () => {
      if (done) return;
      done = true;
      clearTimeout(timer);
      if (overlayReadyWaiters.get(id) === finish) overlayReadyWaiters.delete(id);
      resolve();
    };
    overlayReadyWaiters.set(id, finish);
    timer = setTimeout(finish, timeoutMs);
    win.once("closed", finish);
  });
}

async function openSession(kind, opts = {}) {
  if (session) {
    log("session already active; focusing existing", kind);
    return;
  }
  if (!settings) return;
  hideToast();
  let display = screen.getDisplayNearestPoint(screen.getCursorScreenPoint());
  const fromSettings = !!opts.fromSettings;
  const reopenSettings = !!opts.reopenSettings;
  if (fromSettings && settingsWin && settingsWin.isVisible()) {
    settingsWin.hide();
    if (process.platform === "darwin" && app.dock) app.dock.hide();
    await sleep(320);
    display = screen.getDisplayNearestPoint(screen.getCursorScreenPoint());
  }

  if (kind === "capture") {
    const cap = await getScreenCapture(display);
    if (!cap) {
      if (reopenSettings) showSettings();
      return;
    }
    const win = createOverlayWindow(display);
    overlayWin = win;
    session = { kind: "capture", fromSettings, reopenSettings, display, win, createdAt: Date.now(), imeFloating: false };
    const ready = waitForRendererReady(win);
    await win.loadFile(path.join(__dirname, "overlay.html"));
    sendTo(win, "overlay:init", {
      mode: "capture",
      imageDataUrl: cap.dataUrl,
      imageWidth: cap.width,
      imageHeight: cap.height,
      displayBounds: display.bounds,
      scaleFactor: display.scaleFactor,
      defaultType: settings.lastType === "idea" ? "idea" : "bug",
      lastLocation: settings.lastLocation || "",
      targetName: path.basename(settings.targetPath),
      targetPath: settings.targetPath,
      hotkeyCapture: prettyAccelerator(settings.hotkeys.capture),
      hotkeyText: prettyAccelerator(settings.hotkeys.text),
      platform: process.platform,
    });
    await ready;
    if (!session || session.win !== win || win.isDestroyed()) return;
    app.focus({ steal: true });
    win.show();
    win.focus();
    log("capture overlay shown on display", display.id);
    return;
  }

  if (kind === "text") {
    const win = createTextWindow(display);
    textWin = win;
    session = { kind: "text", fromSettings, reopenSettings, display, win, createdAt: Date.now() };
    const ready = waitForRendererReady(win);
    await win.loadFile(path.join(__dirname, "overlay.html"));
    sendTo(win, "overlay:init", {
      mode: "text",
      defaultType: "idea",
      lastLocation: settings.lastLocation || "",
      targetName: path.basename(settings.targetPath),
      targetPath: settings.targetPath,
      hotkeyCapture: prettyAccelerator(settings.hotkeys.capture),
      hotkeyText: prettyAccelerator(settings.hotkeys.text),
      platform: process.platform,
      displayBounds: display.workArea,
    });
    await ready;
    if (!session || session.win !== win || win.isDestroyed()) return;
    if (process.platform === "darwin") win.setVisibleOnAllWorkspaces(true, { visibleOnFullScreen: true, skipTransformProcessType: true });
    app.focus({ steal: true });
    win.show();
    win.focus();
    log("text window shown");
    return;
  }
}

function finishSession(opts = {}) {
  const sess = session;
  if (!sess) return;
  session = null;
  const { win, reopenSettings, kind } = sess;
  try {
    if (win && !win.isDestroyed()) {
      if (kind === "capture") {
        overlayWin = null;
        win.hide();
        win.destroy();
      } else {
        textWin = null;
        win.hide();
        win.destroy();
      }
    }
  } catch (err) {
    log("finishSession window error", err.message);
  }
  // 把焦点还给原来的窗口（或者从设置触发时回到设置窗）
  setTimeout(() => {
    try {
      if (reopenSettings && settingsWin && !settingsWin.isDestroyed()) {
        showSettings();
        return;
      }
      if (process.platform === "darwin") {
        if (settingsWin && !settingsWin.isDestroyed() && settingsWin.isVisible()) {
          app.focus({ steal: true });
          settingsWin.focus();
        } else if (app.dock) {
          app.hide();
        }
      } else if (settingsWin && !settingsWin.isDestroyed() && settingsWin.isVisible()) {
        settingsWin.focus();
      }
    } catch (err) {
      log("focus restore error", err.message);
    }
  }, 30);
}

async function openTargetDocument() {
  const target = settings.targetPath;
  if (!fs.existsSync(target)) {
    if (!settings.targetInitialized) {
      try {
        await fsp.mkdir(path.dirname(target), { recursive: true });
        await atomicReplaceFile(target, await fsp.readFile(TEMPLATE_PATH));
        settings.targetInitialized = true;
        await saveSettings();
      } catch (err) {
        showToast("打不开记录文档，请检查文件夹是否存在或权限是否足够。", "error", 4500, "open-settings");
        return;
      }
    } else {
      showDialogError("找不到记录文档", `目标文档不在了：\n${target}\n\n请到设置里重新选择一份文档，或在原位置恢复它。`);
      return;
    }
  }
  const err = await shell.openPath(target);
  if (err) showToast("系统没有找到能打开 .docx 的程序。请先在设置里指定，或安装 Word / WPS。", "error", 5500, "open-settings");
}

async function showDialogError(title, message) {
  const win = BrowserWindow.getFocusedWindow() || settingsWin || undefined;
  try {
    await dialog.showMessageBox(win, { type: "error", title, message, buttons: ["好"] });
  } catch {}
}

function openDataFolder() {
  shell.openPath(USER_DATA).catch((err) => log("openDataFolder error", err));
}

function showItemInFolderSafe(p) {
  try {
    if (fs.existsSync(p)) shell.showItemInFolder(p);
    else {
      const dir = path.dirname(p);
      fs.mkdirSync(dir, { recursive: true });
      shell.openPath(dir);
    }
  } catch (err) {
    log("showItemInFolder error", err.message);
  }
}

function buildTargetMenu(forOverlay) {
  const items = [
    { label: "把记录写入哪里？", enabled: false },
    { label: `当前：${path.basename(settings.targetPath)}`, enabled: false },
    { label: shorten(path.dirname(settings.targetPath), 52), enabled: false },
    { type: "separator" },
    {
      label: "选择已有 .docx…",
      click: async () => {
        try {
          await chooseTargetDocument("existing");
        } finally {
          focusActiveSessionWindow();
        }
      },
    },
    {
      label: "新建一份记录文档…",
      click: async () => {
        try {
          await chooseTargetDocument("new");
        } finally {
          focusActiveSessionWindow();
        }
      },
    },
    { type: "separator" },
    { label: "打开当前文档", click: () => openTargetDocument() },
  ];
  return Menu.buildFromTemplate(items);
}

function focusActiveSessionWindow() {
  try {
    const win = session && session.win;
    if (win && !win.isDestroyed()) {
      if (process.platform === "darwin") app.focus({ steal: true });
      win.show();
      win.focus();
    } else if (settingsWin && settingsWin.isVisible()) {
      settingsWin.focus();
    }
  } catch {}
}

// ---------------------------------------------------------------------------
// IPC
// ---------------------------------------------------------------------------

function setupIpc() {
  // ---- 设置页 ----
  ipcMain.handle("settings:get-state", () => publicState());

  ipcMain.handle("settings:set-hotkeys", async (event, candidate) => {
    if (!candidate || typeof candidate !== "object") return { ok: false, error: "快捷键参数无效" };
    const c = validateAccelerator(candidate.capture);
    const t = validateAccelerator(candidate.text);
    if (!c.ok) return { ok: false, error: `框选快捷键：${c.error}` };
    if (!t.ok) return { ok: false, error: `纯文字快捷键：${t.error}` };
    if (c.accelerator === t.accelerator) return { ok: false, error: "两个功能的快捷键不能相同。" };
    const old = { ...settings.hotkeys };
    const res = registerHotkeys({ capture: c.accelerator, text: t.accelerator });
    if (!res.ok) return { ok: false, error: res.error };
    settings.hotkeys = { capture: c.accelerator, text: t.accelerator };
    await saveSettings();
    lastSettings = { ...settings.hotkeys };
    broadcastState();
    return { ok: true };
  });

  ipcMain.handle("settings:set-default-type", async (event, type) => {
    settings.lastType = type === "idea" ? "idea" : "bug";
    await saveSettings();
    broadcastState();
    return { ok: true };
  });

  ipcMain.handle("settings:choose-target", async (event, mode) => {
    const res = await chooseTargetDocument(mode === "new" ? "new" : "existing");
    return res;
  });

  ipcMain.handle("settings:open-target", async () => {
    await openTargetDocument();
    return { ok: true };
  });

  ipcMain.handle("settings:open-folder", () => {
    showItemInFolderSafe(settings.targetPath);
    return { ok: true };
  });

  ipcMain.handle("settings:open-data-folder", () => {
    openDataFolder();
    return { ok: true };
  });

  ipcMain.handle("settings:open-screen-permission", async () => {
    if (process.platform === "darwin") {
      await shell.openExternal("x-apple.systempreferences:com.apple.preference.security?Privacy_ScreenCapture").catch(() => {});
    }
    return { ok: true };
  });

  ipcMain.handle("settings:retry", async () => {
    await flushQueue({ manual: true, toast: true });
    return { ok: true, state: publicState() };
  });

  ipcMain.handle("settings:start-session", async (event, kind) => {
    try {
      await openSession(kind === "text" ? "text" : "capture", { fromSettings: true, reopenSettings: true });
    } catch (err) {
      log("start-session error", err);
      showToast("没能打开记录浮层，请查看日志或重试。", "error", 4200, "open-settings");
    }
    return { ok: true };
  });

  ipcMain.handle("settings:set-auto-launch", async (event, enabled) => {
    const value = !!enabled;
    settings.autoLaunch = value;
    try {
      if (app.isPackaged) {
        const loginItem = { openAtLogin: value, openAsHidden: process.platform === "darwin" };
        // Windows 的开机启动不会自动带上隐藏参数，手动加上，避免每次登录都弹出设置窗口。
        if (process.platform === "win32") loginItem.args = value ? ["--hidden"] : [];
        app.setLoginItemSettings(loginItem);
      }
    } catch (err) {
      log("setLoginItemSettings error", err.message);
      settings.autoLaunch = false;
      await saveSettings();
      broadcastState();
      return { ok: false, error: "系统不允许设置开机启动：" + err.message };
    }
    await saveSettings();
    broadcastState();
    return { ok: true, devNote: !app.isPackaged };
  });

  ipcMain.handle("settings:open-log", async () => {
    if (fs.existsSync(LOG_FILE)) await shell.openPath(LOG_FILE);
    return { ok: true };
  });

  // ---- 记录浮层 ----
  ipcMain.handle("overlay:save", async (event, payload) => {
    const win = BrowserWindow.fromWebContents(event.sender);
    if (!session || !win || win !== session.win) return { ok: false, error: "记录窗口已失效，请重新按热键。" };
    try {
      await enqueueEntry(payload, { textOnly: session.kind === "text" });
    } catch (err) {
      log("enqueueEntry failed", err.userMessage || err.message);
      return { ok: false, error: err.userMessage || "没能保存到本机，请重试。" };
    }
    finishSession({ saved: true });
    // 先让窗口消失，再开始写文档；写文档的结果由 toast 告知
    setTimeout(() => {
      flushQueue({ manual: true, toast: true }).catch((e) => log("flush after save error", e));
    }, 260);
    return { ok: true };
  });

  ipcMain.on("overlay:cancel", (event) => {
    const win = BrowserWindow.fromWebContents(event.sender);
    if (!session || !win || win !== session.win) return;
    log("overlay cancelled", session.kind);
    finishSession({ saved: false });
  });

  ipcMain.on("overlay:choose-target", (event) => {
    const win = BrowserWindow.fromWebContents(event.sender);
    if (!session || !win || win !== session.win) return;
    const menu = buildTargetMenu(true);
    menu.popup({ window: win });
  });

  ipcMain.on("overlay:ready", (event) => {
    const finish = overlayReadyWaiters.get(event.sender.id);
    if (finish) finish();
  });

  ipcMain.on("overlay:resize", (event, height) => {
    if (!session || session.kind !== "text") return;
    const win = BrowserWindow.fromWebContents(event.sender);
    if (!win || win !== session.win || win.isDestroyed()) return;
    const h = Math.max(320, Math.min(760, Math.round(Number(height) || 520)));
    const bounds = win.getBounds();
    if (bounds.height !== h) {
      win.setBounds({ x: bounds.x, y: bounds.y, width: bounds.width, height: h }, false);
    }
  });

  ipcMain.on("overlay:log", (event, ...args) => {
    log("[overlay]", ...args);
  });

  // macOS：Chromium 的输入法候选栏固定在普通浮动层级（约 level 20）。
  // 框选蒙层默认在 screen-saver 级（1000），会盖住候选栏；当光标进入文字
  // 输入控件时临时降到 floating(3)，离开输入框再升回去。只对 capture 生效，
  // 纯文字小窗本身就在 floating。其他平台保持原层级。
  ipcMain.on("overlay:ime-mode", (event, active) => {
    if (process.platform !== "darwin") return;
    const win = BrowserWindow.fromWebContents(event.sender);
    if (!session || !win || win !== session.win || session.kind !== "capture" || win.isDestroyed()) return;
    const want = !!active;
    if (session.imeFloating === want) return;
    session.imeFloating = want;
    try {
      win.setAlwaysOnTop(true, want ? "floating" : "screen-saver");
      log("overlay window level →", want ? "floating (IME)" : "screen-saver");
    } catch (err) {
      log("set overlay ime level failed", err.message);
    }
  });

  // ---- Toast ----
  ipcMain.on("toast:click", () => {
    const action = toastClickAction;
    hideToast();
    if (action === "open-doc") openTargetDocument();
    else if (action === "open-settings") showSettings("queue");
  });
}

// ---------------------------------------------------------------------------
// 启动 / 生命周期
// ---------------------------------------------------------------------------

async function startApp() {
  settings = loadSettings();
  lastSettings = { ...settings.hotkeys };
  ensureDirs();
  log("=== app start", APP_VERSION, process.platform, process.arch, "packaged:", app.isPackaged, "===");
  log("userData:", USER_DATA, "target:", settings.targetPath);
  await ensureTargetDocumentOnStartup();
  await refillPendingCount();
  setupIpc();
  createTray();

  const reg = registerHotkeys(settings.hotkeys);
  log("hotkeys registered:", JSON.stringify(prettyAccelerator(settings.hotkeys.capture)), JSON.stringify(prettyAccelerator(settings.hotkeys.text)), reg);
  if (!reg.ok) {
    showSettings("hotkeys");
  }
  startQueuePolling();
  broadcastState();
  if (pendingCount > 0) {
    setTimeout(() => flushQueue({ manual: false, toast: true }).catch((e) => log("startup flush error", e)), 700);
  }
  // 启动后至少有一个窗口可接收状态更新也不影响；设置窗按需创建。
  if (process.platform === "darwin" && app.dock) app.dock.hide();
  // 手动打开应用时给出可见入口；开机自启时带 --hidden，只在菜单栏 / 托盘待命。
  if (reg.ok && !process.argv.includes("--hidden")) showSettings();
}

if (gotLock) {
  app.on("second-instance", () => {
    showSettings();
  });

  app.whenReady().then(async () => {
    try {
      await startApp();
    } catch (err) {
      log("startApp fatal", err);
      try {
        dialog.showErrorBox("灵感大王启动失败", String(err && err.stack ? err.stack : err));
      } catch {}
    }
  });

  app.on("activate", () => {
    showSettings();
  });

  app.on("window-all-closed", () => {
    // 常驻托盘 / 菜单栏，不在这里退出
  });

  app.on("before-quit", () => {
    isQuitting = true;
    if (pollTimer) clearInterval(pollTimer);
    globalShortcut.unregisterAll();
  });

  app.on("will-quit", () => {
    globalShortcut.unregisterAll();
  });
}
