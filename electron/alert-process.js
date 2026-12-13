// Fullscreen meeting alert on Linux. Runs as its own process, started by the app with
// --ozone-platform=x11: on Wayland an app can't choose the monitor of its windows (they all
// open on the same one), while under XWayland each window opens fullscreen on its monitor.
//
// Talks to the app through JSON lines: stdin receives { type: "alert", data }, stdout sends
// { type: "action", action } ("join" | "snooze" | "dismiss").
import { app } from "electron";
import path from "node:path";
import readline from "node:readline";
import { openAlertWindows } from "./alert-windows.js";

// Its own profile: the app's one is locked by the app.
app.setPath("userData", path.join(app.getPath("userData"), "meeting-alert"));

let alert = null;
let data = null;

readline.createInterface({ input: process.stdin }).on("line", (line) => {
  let message;
  try {
    message = JSON.parse(line);
  } catch {
    return;
  }
  if (message.type !== "alert") return;
  data = message.data;
  alert?.update(data);
});
// The app went away: so does the alert.
process.stdin.on("end", () => (alert ? alert.close("dismiss") : app.quit()));

app.whenReady().then(() => {
  alert = openAlertWindows((action) => {
    process.stdout.write(`${JSON.stringify({ type: "action", action })}\n`);
    app.quit();
  });
  if (data) alert.update(data);
});
