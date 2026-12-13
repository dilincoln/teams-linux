// The fullscreen meeting alert: one window per monitor, all showing the same meeting. Any action
// ("join" | "snooze" | "dismiss") closes every window. On Linux it runs in its own process (see
// alert-process.js); on Windows, where an app can choose the monitor of its windows, in the app's.
import { BrowserWindow, ipcMain, screen } from "electron";
import path from "node:path";
import { fileURLToPath } from "node:url";

const here = path.dirname(fileURLToPath(import.meta.url));

/** Opens the windows; `onAction` runs once. Returns { update(data), close(action) }. */
export function openAlertWindows(onAction) {
  const windows = [];
  let data = null;
  let closing = false;

  const onMessage = (e, action) => {
    if (windows.some((win) => !win.isDestroyed() && win.webContents === e.sender)) close(action);
  };

  function close(action) {
    if (closing) return;
    closing = true;
    ipcMain.off("alert-action", onMessage);
    onAction(action);
    for (const win of windows) if (!win.isDestroyed()) win.destroy();
  }

  function show() {
    if (closing || !data || !windows.length || !windows.every((win) => win.isVisible())) return;
    for (const win of windows) win.webContents.send("alert", data);
    // Keyboard focus (Enter/Esc) on the monitor where the mouse is.
    const cursor = screen.getDisplayNearestPoint(screen.getCursorScreenPoint()).id;
    (windows.find((win) => win.displayId === cursor) ?? windows[0]).focus();
  }

  ipcMain.on("alert-action", onMessage);
  for (const display of screen.getAllDisplays()) {
    const win = new BrowserWindow({
      ...display.bounds,
      fullscreen: true,
      frame: false,
      alwaysOnTop: true,
      skipTaskbar: true,
      show: false,
      icon: path.join(here, "assets", "icon.png"),
      title: "Meeting — Teams",
      backgroundColor: "#0d0d12",
      webPreferences: {
        preload: path.join(here, "preload-alert.cjs"),
        contextIsolation: true,
        sandbox: true,
      },
    });
    win.displayId = display.id;
    win.setMenu(null);
    win.loadFile(path.join(here, "ui", "alert.html"));
    win.once("ready-to-show", () => {
      win.showInactive();
      show();
    });
    // Closed some other way (Alt+F4): same as Dismiss, and the other monitors close too.
    win.on("close", () => close("dismiss"));
    windows.push(win);
  }

  return {
    update(next) {
      data = next;
      show();
    },
    close,
  };
}
