import { _electron as electron } from "playwright"
import { mkdtempSync, writeFileSync, mkdirSync, readFileSync, rmSync } from "node:fs"
import { tmpdir } from "node:os"
import { join, resolve } from "node:path"
import assert from "node:assert/strict"
import { execFileSync } from "node:child_process"
import { dirname } from "node:path"

const root = mkdtempSync(join(tmpdir(), "folio-desktop-"))
const file = join(root, "test.csv")
writeFileSync(file, "name,units\nPlum,15\n")
mkdirSync(join(root, "profile", "User"), { recursive: true })
writeFileSync(
  join(root, "profile", "User", "settings.json"),
  JSON.stringify({
    "workbench.startupEditor": "none",
    "update.mode": "none",
    "telemetry.telemetryLevel": "off",
    "extensions.autoCheckUpdates": false,
    "extensions.autoUpdate": false,
    "security.workspace.trust.enabled": false,
    "workbench.tips.enabled": false,
    "chat.disableAIFeatures": true,
  })
)
const env = { ...process.env }
for (const k of Object.keys(env)) if (k.startsWith("VSCODE_") || k.startsWith("ELECTRON_")) delete env[k]
const isolated = [
  "--user-data-dir=" + join(root, "profile"),
  "--extensions-dir=" + join(root, "extensions"),
]
if (process.env.FOLIO_VSIX) {
  execFileSync(
    join(dirname(process.env.VSCODE_BIN), "bin", "code"),
    [...isolated, "--install-extension", resolve(process.env.FOLIO_VSIX)],
    { env, stdio: "inherit", timeout: 30000 }
  )
}
const app = await electron.launch({
  executablePath: process.env.VSCODE_BIN,
  env,
  timeout: 20000,
  args: [
    ...(process.env.HEADLESS ? ["--ozone-platform=headless"] : []),
    "--disable-gpu",
    "--skip-welcome",
    "--skip-release-notes",
    "--disable-workspace-trust",
    "--disable-telemetry",
    "--disable-updates",
    "--no-sandbox",
    "--disable-dev-shm-usage",
    ...isolated,
    ...(process.env.FOLIO_VSIX ? [] : ["--extensionDevelopmentPath=" + resolve(".")]),
  ],
})
let win
try {
  win = await app.firstWindow({ timeout: 20000 })
  const failures = []
  win.on("console", (m) => {
    if (m.type() === "error") {
      console.warn(m.text().slice(0, 250))
      if (m.text().includes("backup tracker")) failures.push(m.text())
    }
  })
  win.setDefaultTimeout(10000)
  await app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0].setSize(1150, 750))
  await win.locator(".monaco-workbench").waitFor()
  await win.waitForTimeout(3500)
  await win.keyboard.press("Control+p")
  const quick = win.locator(".quick-input-widget input").first()
  await quick.fill(file)
  await win.waitForTimeout(600)
  await win.keyboard.press("Enter")
  const editor = win.frameLocator("iframe.webview").frameLocator("#active-frame")
  await editor.locator('.cell[data-r="1"][data-c="1"]').click()
  await editor.locator(".inline").fill("26")
  await editor.getByRole("button", { name: "Save", exact: true }).click()
  await editor.locator(".status", { hasText: "Saved" }).waitFor()
  assert.equal(readFileSync(file, "utf8"), "name,units\nPlum,26\n")
  await editor.getByRole("button", { name: "Undo", exact: true }).click()
  await editor.locator('.cell[data-r="1"][data-c="1"]', { hasText: "15" }).waitFor()
  await win.waitForTimeout(2300)
  assert.deepEqual(failures, [])
  await editor.getByRole("button", { name: "Redo", exact: true }).click()
  await editor.locator('.cell[data-r="1"][data-c="1"]', { hasText: "26" }).waitFor()
  console.log("VS Code opened the custom editor and applied save and undo.")
} catch (error) {
  console.error((await win?.locator("body").innerText())?.slice(0, 600))
  console.error(win?.frames().map((f) => f.url().slice(0, 125)))
  await win?.screenshot({ path: join(tmpdir(), "folio-desktop-error.png") })
  throw error
} finally {
  await app.close()
  rmSync(root, { recursive: true, force: true })
}
