const { app, BrowserWindow } = require("electron");
const path = require("node:path");

const DEV_SERVER_URL = "http://localhost:5173";

// Keep user data next to the portable executable so it survives relaunches and sharing.
if (process.env.PORTABLE_EXECUTABLE_DIR) {
  app.setPath("userData", path.join(process.env.PORTABLE_EXECUTABLE_DIR, "goal-splitter-data"));
}

function createMainWindow() {
  const mainWindow = new BrowserWindow({
    title: "Goal Splitter",
    width: 1480,
    height: 960,
    minWidth: 1120,
    minHeight: 720,
    autoHideMenuBar: true,
    webPreferences: {
      preload: path.join(__dirname, "preload.cjs"),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: false,
    },
  });

  if (app.isPackaged) {
    mainWindow.loadFile(path.join(__dirname, "..", "dist", "index.html"));
    return;
  }

  mainWindow.loadURL(DEV_SERVER_URL);
}

app.whenReady().then(() => {
  createMainWindow();

  app.on("activate", () => {
    if (BrowserWindow.getAllWindows().length === 0) createMainWindow();
  });
});

app.on("window-all-closed", () => {
  if (process.platform !== "darwin") app.quit();
});
