import { _electron as electron } from "playwright"
import { zipSync, unzipSync } from "fflate"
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
    "window.dialogStyle": "custom",
    "files.simpleDialog.enable": true,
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
  const editor = win.frameLocator("iframe.webview").last().frameLocator("#active-frame")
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
  const reload = editor.getByRole("button", { name: "Reload", exact: true })
  const second = editor.locator('.cell[data-r="1"][data-c="1"]')
  writeFileSync(file, "name,units\nPlum,47\n")
  await reload.click()
  await second.filter({ hasText: "47" }).waitFor()
  await second.click()
  await editor.locator(".inline").fill("59")
  const copy = join(root, "export.csv")
  await editor.getByRole("button", { name: "Download", exact: true }).click()
  await quick.waitFor()
  await quick.fill(copy)
  await win.waitForTimeout(450)
  await win.keyboard.press("Enter")
  await editor.getByText("Copy downloaded", { exact: true }).waitFor()
  assert.equal(readFileSync(copy, "utf8"), "name,units\nPlum,59\n")
  assert.equal(readFileSync(file, "utf8"), "name,units\nPlum,47\n")
  writeFileSync(file, '"incomplete')
  await reload.click()
  await win
    .getByRole("button", { name: /Discard and Reload/ })
    .last()
    .click()
  await editor.locator(".toast", { hasText: "Unclosed" }).waitFor()
  assert.equal(await second.textContent(), "59")
  await win.locator(".tabs-container .tab.active.dirty").first().waitFor()
  writeFileSync(file, "name,units\nPlum,47\n")
  await reload.click()
  await win
    .getByRole("button", { name: /Cancel/ })
    .last()
    .click()
  await second.filter({ hasText: "59" }).waitFor()
  await reload.click()
  await win
    .getByRole("button", { name: /Discard and Reload/ })
    .last()
    .click()
  await second.filter({ hasText: "47" }).waitFor()
  await win.locator(".tabs-container .tab.active.dirty").waitFor({ state: "hidden" })
  await editor.getByRole("button", { name: "Undo", exact: true }).click()
  await win.waitForTimeout(400)
  assert.equal(await second.textContent(), "47")
  const exercise = join(root, "data.xlsx")
  const parts = unzipSync(readFileSync("templates/practice.xlsx"))
  const sheet = "xl/worksheets/sheet1.xml"
  parts[sheet] = Buffer.from(Buffer.from(parts[sheet]).toString().replace("Juniper", "Juniper \uFFFD"))
  writeFileSync(exercise, zipSync(parts))
  await win.keyboard.press("Control+p")
  await quick.fill(exercise)
  await win.waitForTimeout(600)
  await win.keyboard.press("Enter")
  await editor.locator('.cell[data-r="1"][data-c="0"]', { hasText: "Juniper \uFFFD" }).waitFor()
  await editor.getByRole("button", { name: "Exercises", exact: true }).click()
  await editor.locator('.cell[data-r="4"][data-c="0"]').click()
  await editor.locator(".inline").fill("North")
  await win.keyboard.press("Tab")
  await editor.locator(".formula").fill("=COUNTIF('[1]Studio orders'!$B$2:$B$25,$A5)")
  await win.keyboard.press("Enter")
  await editor.locator('.cell[data-r="4"][data-c="1"]', { hasText: "6" }).waitFor()
  await editor.getByRole("button", { name: "Save", exact: true }).click()
  await editor.locator(".status", { hasText: "Saved" }).waitFor()
  const xml = Buffer.from(unzipSync(readFileSync(exercise))["xl/worksheets/sheet2.xml"]).toString()
  assert.ok(xml.includes("<f>COUNTIF('Studio orders'!$B$2:$B$25,$A5)</f><v>6</v>"))
  assert.deepEqual(failures, [])
  console.log(
    "VS Code passed CSV editing, undo, redo, reload, download, XLSX Unicode opening and cross-sheet COUNTIF."
  )
} catch (error) {
  console.error((await win?.locator("body").innerText())?.slice(0, 600))
  console.error(win?.frames().map((f) => f.url().slice(0, 125)))
  await win?.screenshot({ path: join(tmpdir(), "folio-desktop-error.png") })
  throw error
} finally {
  await app.close()
  rmSync(root, { recursive: true, force: true })
}
