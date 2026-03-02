const { contextBridge } = require("electron");

contextBridge.exposeInMainWorld("goalSplitterDesktop", {
  isDesktopApp: true,
});
