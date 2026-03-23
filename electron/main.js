const { app, BrowserWindow, dialog, shell, ipcMain, screen } = require("electron");
const path = require("path");

// AJUSTA ESTA RUTA si tu archivo no está aquí:
const { runConciliation } = require("../core/conciliador");

let win;

function createWindow() {
  const { workAreaSize } = screen.getPrimaryDisplay();

  win = new BrowserWindow({
    width: Math.max(1100, Math.floor(workAreaSize.width * 0.9)),
    height: Math.max(760, Math.floor(workAreaSize.height * 0.9)),
    minWidth: 1100,
    minHeight: 760,
    resizable: true,
    backgroundColor: "#eef5f9",
    title: "Conciliación SAT vs SAE",
    show: false,
    webPreferences: {
      preload: path.join(__dirname, "preload.js"),
      contextIsolation: true,
      nodeIntegration: false
    }
  });

  win.loadFile(path.join(__dirname, "../renderer/index.html"));
  win.maximize();
  win.show();
}

app.whenReady().then(createWindow);

app.on("window-all-closed", () => {
  if (process.platform !== "darwin") app.quit();
});

app.on("activate", () => {
  if (BrowserWindow.getAllWindows().length === 0) createWindow();
});

// ---------- IPC ----------
ipcMain.handle("pick-file", async (_evt, { title, filters }) => {
  const result = await dialog.showOpenDialog(win, {
    title: title || "Selecciona un archivo",
    properties: ["openFile"],
    filters: filters || [{ name: "Excel", extensions: ["xlsx", "xls"] }]
  });
  if (result.canceled || result.filePaths.length === 0) return null;
  return result.filePaths[0];
});

ipcMain.handle("pick-save", async (_evt, { defaultPath }) => {
  const result = await dialog.showSaveDialog(win, {
    title: "Guardar conciliación",
    defaultPath: defaultPath || "CONCILIACION.xlsx",
    filters: [{ name: "Excel", extensions: ["xlsx"] }]
  });
  if (result.canceled || !result.filePath) return null;
  return result.filePath;
});

function validatePayload(payload) {
  const { satPath, saePath, mes, outPath } = payload || {};

  if (!satPath) throw new Error("Selecciona el archivo SAT.");
  if (!saePath) throw new Error("Selecciona el archivo SAE.");
  if (!outPath) throw new Error("Selecciona dónde guardar el archivo de salida.");

  if (!mes) throw new Error("Captura el mes en formato YYYY-MM (ej. 2025-08).");
  const okMes = /^\d{4}-\d{2}$/.test(String(mes).trim());
  if (!okMes) throw new Error('Mes inválido. Usa formato YYYY-MM (ej. "2025-08").');

  return {
    satPath,
    saePath,
    mes: String(mes).trim(),
    outPath
  };
}

ipcMain.handle("run", async (_evt, payload) => {
  try {
    const clean = validatePayload(payload);
    const res = await runConciliation(clean);
    return { ok: true, result: res };
  } catch (err) {
    return { ok: false, error: err?.message || String(err) };
  }
});

ipcMain.handle("open-path", async (_evt, { path: p, mode }) => {
  if (!p) return false;
  if (mode === "folder") {
    shell.showItemInFolder(p);
    return true;
  }
  await shell.openPath(p);
  return true;
});
