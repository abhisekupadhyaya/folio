import * as vscode from "vscode"
import { Worker } from "node:worker_threads"
import { randomBytes } from "node:crypto"
import { basename, extname, join } from "node:path"
import { mkdtemp, rm } from "node:fs/promises"
import { tmpdir } from "node:os"

import type { Patch, Theme } from "./model"

const type = "folio.office",
  themes: Theme[] = ["system", "light", "dark", "oled"]
const getTheme = () => vscode.workspace.getConfiguration("folio").get<Theme>("theme", "system")
const setTheme = (theme: Theme) =>
  vscode.workspace.getConfiguration("folio").update("theme", theme, vscode.ConfigurationTarget.Global)
const open = (uri: vscode.Uri) => vscode.commands.executeCommand("vscode.openWith", uri, type)
function local(uri: vscode.Uri) {
  if (!["file", "vscode-remote"].includes(uri.scheme))
    throw Error("Folio needs a local file or a file on the workspace host.")
  return uri.fsPath
}

class FileDocument implements vscode.CustomDocument {
  private worker: Worker
  private seq = 0
  private pending = new Map<number, { resolve: (value: any) => void; reject: (err: Error) => void }>()
  panel?: vscode.WebviewPanel
  progress?: vscode.Progress<{ message: string }>
  private stopped = false
  generation = 0
  reloading = false
  private editId = 0
  revision = 0
  saved = 0
  nextRevision() {
    return ++this.editId
  }
  get dirty() {
    return this.revision !== this.saved
  }
  async reload() {
    // The worker swaps sessions only after the replacement parses successfully.
    await this.request("load", { path: local(this.uri) })
    this.generation++
    this.saved = this.revision = 0
    await this.refresh()
    this.send({ event: "saved" })
  }
  constructor(
    readonly uri: vscode.Uri,
    context: vscode.ExtensionContext
  ) {
    this.worker = new Worker(context.asAbsolutePath("dist/worker.js"))
    this.worker.on("message", ({ id, result, error, progress }) => {
      if (progress !== undefined) {
        this.progress?.report({ message: Math.round(progress * 100) + "% indexed" })
        return
      }
      const job = this.pending.get(id)
      this.pending.delete(id)
      if (error) job?.reject(Error(error))
      else job?.resolve(result)
    })
    this.worker.on("error", (err) => this.fail(err))
    this.worker.on("exit", () => this.fail(Error("The file worker exited. Reopen the editor.")))
  }
  private fail(err: Error) {
    this.stopped = true
    for (const task of this.pending.values()) task.reject(err)
    this.pending.clear()
  }
  request<T = unknown>(action: string, args: unknown = {}) {
    return new Promise<T>((resolve, reject) => {
      if (this.stopped) return reject(Error("Editor worker unavailable."))
      const id = ++this.seq
      this.pending.set(id, { resolve, reject })
      this.worker.postMessage({ id, action, args })
    })
  }
  send(message: unknown) {
    return this.panel?.webview.postMessage(message)
  }
  async refresh() {
    await this.send({
      event: "model",
      model: await this.request("model"),
      file: basename(this.uri.fsPath),
      theme: getTheme(),
    })
  }
  dispose() {
    this.panel = undefined
    void this.worker.terminate()
  }
}
class Provider implements vscode.CustomEditorProvider<FileDocument> {
  private events = new vscode.EventEmitter<vscode.CustomDocumentEditEvent<FileDocument>>()
  onDidChangeCustomDocument = this.events.event
  constructor(private context: vscode.ExtensionContext) {
    context.subscriptions.push(this.events)
  }
  async openCustomDocument(
    uri: vscode.Uri,
    ctx: vscode.CustomDocumentOpenContext,
    token: vscode.CancellationToken
  ) {
    const path = local(uri)
    const file = new FileDocument(uri, this.context)
    const cancel = token.onCancellationRequested(() => file.dispose())
    try {
      await vscode.window.withProgress(
        { title: "Opening " + basename(path), location: vscode.ProgressLocation.Window },
        async (progress) => {
          file.progress = progress
          await file.request("load", {
            path,
            backup: ctx.backupId
              ? await vscode.workspace.fs.readFile(vscode.Uri.parse(ctx.backupId))
              : undefined,
          })
        }
      )
      if (ctx.backupId) file.revision = file.nextRevision()
      return file
    } catch (e) {
      file.dispose()
      throw e
    } finally {
      file.progress = undefined
      cancel.dispose()
    }
  }
  private async download(file: FileDocument) {
    const ext = extname(file.uri.path)
    const name = basename(file.uri.path, ext) + " copy" + ext
    const remote =
      vscode.env.remoteName && this.context.extension.extensionKind === vscode.ExtensionKind.Workspace
    // In a remote workspace the desktop's file scheme is exposed as vscode-local.
    const dest = await vscode.window.showSaveDialog({
      defaultUri: remote
        ? vscode.Uri.from({ scheme: "vscode-local", path: "/" + name })
        : vscode.Uri.joinPath(file.uri, "..", name),
      filters: { Folio: [ext.slice(1)] },
      saveLabel: "Download",
      title: "Download a copy",
    })
    if (!dest) return false
    if (extname(dest.path).toLowerCase() !== ext.toLowerCase())
      throw Error("Use a " + ext + " filename.")
    await vscode.window.withProgress(
      { location: vscode.ProgressLocation.Window, title: "Downloading " + basename(dest.path) },
      async () => {
        if (dest.scheme !== "vscode-local") {
          await file.request("download", { dest: local(dest) })
          return
        }
        // Let VS Code transfer the copy between hosts without buffering it in the webview.
        const folder = await mkdtemp(join(tmpdir(), "folio-"))
        try {
          const snapshot = join(folder, "copy" + ext)
          await file.request("download", { dest: snapshot })
          await vscode.workspace.fs.copy(vscode.Uri.file(snapshot), dest, { overwrite: true })
        } finally {
          await rm(folder, { force: true, recursive: true })
        }
      }
    )
    return true
  }
  private async reload(file: FileDocument, panel: vscode.WebviewPanel) {
    if (file.reloading) return false
    file.reloading = true
    try {
      // Wait for a pending edit to reach the worker before checking the save point.
      await file.request("sync")
      const dirty = file.dirty || vscode.window.tabGroups.activeTabGroup.activeTab?.isDirty
      if (dirty) {
        const choice = await vscode.window.showWarningMessage(
          "Reload " + basename(file.uri.path) + " from disk?",
          {
            modal: true,
            detail:
              "Unsaved edits in Folio will be discarded. Cancel and use Download to keep a copy first.",
          },
          "Discard and Reload"
        )
        if (!choice) return false
      }
      if (!panel.active) return false
      await vscode.window.withProgress(
        { title: "Reloading " + basename(file.uri.path), location: vscode.ProgressLocation.Window },
        async (progress) => {
          file.progress = progress
          await file.reload()
        }
      )
      // Reset VS Code's dirty state only after the disk version is available.
      if (dirty && panel.active) await vscode.commands.executeCommand("workbench.action.files.revert")
      return true
    } finally {
      file.progress = undefined
      file.reloading = false
    }
  }
  async resolveCustomEditor(file: FileDocument, panel: vscode.WebviewPanel) {
    file.panel = panel
    const web = panel.webview
    const asset = (path: string) => vscode.Uri.joinPath(this.context.extensionUri, path)
    web.options = { enableScripts: true, localResourceRoots: [asset("dist"), asset("web")] }
    const watch = vscode.workspace.onDidChangeConfiguration((e) => {
      if (e.affectsConfiguration("folio.theme")) file.send({ event: "theme", theme: getTheme() })
    })
    const listener = web.onDidReceiveMessage(async (msg) => {
      try {
        switch (msg.action) {
          case "ready":
            await file.refresh()
            return
          case "reload":
          case "download": {
            const result =
              panel.active &&
              (msg.action === "reload" ? await this.reload(file, panel) : await this.download(file))
            file.send({ reply: msg.id, result })
            return
          }
          case "edit": {
            const patch: Patch = msg.patch
            const undo = await file.request<Patch>("edit", { patch })
            const generation = file.generation,
              previous = file.revision,
              next = file.nextRevision()
            file.revision = next
            const apply = async (patch: Patch, revision: number) => {
              if (generation !== file.generation) return
              await file.request("edit", { patch })
              file.revision = revision
              await file.refresh()
              file.send({ event: file.dirty ? "dirty" : "saved" })
            }
            this.events.fire({
              document: file,
              label: msg.label || "Edit",
              undo: () => apply(undo, previous),
              redo: () => apply(patch, next),
            })
            file.send({ event: "dirty" })
            return
          }
          case "range":
          case "view":
          case "find":
          case "profile":
          case "cancel": {
            const result = await file.request(msg.action, msg)
            file.send({ reply: msg.id, result })
            return
          }
          case "theme":
            if (themes.includes(msg.theme)) await setTheme(msg.theme)
            return
          case "command": {
            if (!panel.active) return
            if (msg.command === "undo" && file.revision === 0) return
            const allowed: Record<string, string> = {
              save: "workbench.action.files.save",
              undo: "undo",
              redo: "redo",
              practice: "folio.learn",
              open: "folio.open",
              raw: "workbench.action.reopenWithEditor",
            }
            if (Object.hasOwn(allowed, msg.command)) {
              if (msg.command === "raw")
                await vscode.commands.executeCommand(
                  "vscode.openWith",
                  file.uri,
                  "default",
                  panel.viewColumn
                )
              else await vscode.commands.executeCommand(allowed[msg.command])
            }
            return
          }
        }
      } catch (e) {
        const error = e instanceof Error ? e.message : String(e)
        file.send({ reply: msg.id, error })
        if (msg.action === "edit") {
          void vscode.window.showErrorMessage(error)
          await file.refresh()
        }
      }
    })
    panel.onDidDispose(() => {
      watch.dispose()
      listener.dispose()
      file.panel = undefined
    })
    const nonce = randomBytes(18).toString("hex")
    web.html =
      '<!doctype html><html lang="en"><head><meta charset="utf-8">' +
      "<meta http-equiv=\"Content-Security-Policy\" content=\"default-src 'none'; script-src 'nonce-" +
      nonce +
      "'; style-src " +
      web.cspSource +
      " 'unsafe-inline'; img-src data:;\">" +
      '<meta name="viewport" content="width=device-width, initial-scale=1"><link rel="stylesheet" href="' +
      web.asWebviewUri(asset("web/style.css")) +
      '"></head>' +
      '<body><div id="app"></div><script nonce="' +
      nonce +
      '" src="' +
      web.asWebviewUri(asset("dist/app.js")) +
      '"></script></body></html>'
  }
  async saveCustomDocument(file: FileDocument) {
    await file.request("save")
    file.saved = file.revision
    file.send({ event: "saved" })
  }
  async saveCustomDocumentAs(file: FileDocument, dest: vscode.Uri) {
    await file.request("save", { dest: local(dest) })
  }
  async revertCustomDocument(file: FileDocument) {
    if (!file.reloading) await file.reload()
  }
  async backupCustomDocument(file: FileDocument, ctx: vscode.CustomDocumentBackupContext) {
    const dest = ctx.destination
    const bytes = await file.request<Uint8Array>("backup")
    await vscode.workspace.fs.createDirectory(vscode.Uri.joinPath(dest, ".."))
    await vscode.workspace.fs.writeFile(dest, bytes)
    return {
      id: ctx.destination.toString(),
      delete: () => {
        void vscode.workspace.fs.delete(ctx.destination).then(undefined, () => {})
      },
    }
  }
}

export function activate(ctx: vscode.ExtensionContext) {
  const register = (name: string, handler: () => unknown) =>
    ctx.subscriptions.push(vscode.commands.registerCommand("folio." + name, handler))
  ctx.subscriptions.push(
    vscode.window.registerCustomEditorProvider(type, new Provider(ctx), {
      webviewOptions: { retainContextWhenHidden: true },
      supportsMultipleEditorsPerDocument: false,
    })
  )
  register("open", async () => {
    const file = await vscode.window.showOpenDialog({
      canSelectMany: false,
      filters: { Folio: ["xlsx", "csv", "tsv", "docx", "pptx"] },
    })
    if (file?.[0]) await open(file[0])
  })
  register("theme", async () => {
    const theme = await vscode.window.showQuickPick(themes, { title: "Folio theme" })
    if (theme) await setTheme(theme as Theme)
  })
  for (const [name, ext] of Object.entries({
    newCsv: "csv",
    newWorkbook: "xlsx",
    newDocument: "docx",
    newSlides: "pptx",
    learn: "xlsx",
  })) {
    register(name, async () => {
      const sample = name === "learn",
        root = vscode.workspace.workspaceFolders?.[0]?.uri
      const filename = (sample ? "Studio orders" : "Untitled") + "." + ext
      const uri = await vscode.window.showSaveDialog({
        defaultUri: root ? vscode.Uri.joinPath(root, filename) : undefined,
        filters: { Folio: [ext] },
        saveLabel: sample ? "Create practice workbook" : "Create",
      })
      if (!uri) return
      if (extname(local(uri)).toLowerCase() !== "." + ext) throw Error("Use a ." + ext + " filename.")
      const bytes =
        ext === "csv"
          ? new Uint8Array()
          : await vscode.workspace.fs.readFile(
              vscode.Uri.joinPath(
                ctx.extensionUri,
                "templates",
                (sample ? "practice" : "blank") + "." + ext
              )
            )
      await vscode.workspace.fs.writeFile(uri, bytes)
      await open(uri)
    })
  }
}
