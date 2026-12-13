// Screen sharing picker. Linux has the system's (portal); on Windows Electron offers none, so the
// app shows its own: nothing is shared without the user choosing it.
import { BrowserWindow, desktopCapturer, ipcMain } from "electron";
import path from "node:path";
import { fileURLToPath } from "node:url";

const here = path.dirname(fileURLToPath(import.meta.url));

/** Resolves to the chosen desktopCapturer source, or null if the user gave up. */
export async function pickScreenSource(parent) {
  const sources = await desktopCapturer.getSources({
    types: ["screen", "window"],
    thumbnailSize: { width: 320, height: 180 },
  });
  return new Promise((resolve) => {
    const picker = new BrowserWindow({
      parent,
      modal: true,
      width: 760,
      height: 560,
      minimizable: false,
      maximizable: false,
      show: false,
      title: "Share your screen — Teams",
      icon: path.join(here, "assets", "icon.png"),
      backgroundColor: "#1f1f1f",
      webPreferences: {
        preload: path.join(here, "preload-picker.cjs"),
        contextIsolation: true,
        sandbox: true,
      },
    });
    let picked = null;
    const onPick = (e, id) => {
      if (e.sender !== picker.webContents) return;
      picked = sources.find((source) => source.id === id) ?? null;
      picker.close();
    };
    ipcMain.on("picker-pick", onPick);
    picker.on("closed", () => {
      ipcMain.off("picker-pick", onPick);
      resolve(picked);
    });
    picker.setMenu(null);
    picker.webContents.once("did-finish-load", () => {
      picker.webContents.send(
        "sources",
        sources.map(({ id, name, thumbnail }) => ({
          id,
          name,
          screen: id.startsWith("screen:"),
          image: thumbnail.isEmpty() ? null : thumbnail.toDataURL(),
        })),
      );
      picker.show();
    });
    picker.loadFile(path.join(here, "ui", "picker.html"));
  });
}
