import { type Model, type Theme } from "../src/model"
import {
  div,
  bar,
  foot,
  stage,
  rail,
  spacer,
  clear,
  button,
  el,
  icon,
  command,
  request,
  toast,
  send,
  divider,
  panel,
  closeRail,
  status,
  type Icon,
} from "./ui"
import { sheets } from "./sheets"
import { write } from "./write"
import { slides } from "./slides"

const logo = div("brandmark", el("i"), el("i"), el("i"))
const brand = div("brand", logo, el("b", "", "Folio"))
const mode = el("span", "mode")
const filename = el("span", "filename")
const themeIcons: Record<Theme, Icon> = {
  system: "Monitor",
  light: "Sun",
  dark: "Moon",
  oled: "Contrast",
}
let kind: Model["kind"] = "grid"
const palette = div("popup")
const themeButton = button("Monitor", "Color theme", () => (palette.hidden = !palette.hidden))
palette.hidden = true
function setTheme(t: Theme) {
  document.body.dataset.theme = t
  themeButton.replaceChildren(icon(themeIcons[t]))
  palette.replaceChildren(el("small", "eyebrow", "Appearance"))
  for (const theme of Object.keys(themeIcons) as Theme[]) {
    const b = button(
      themeIcons[theme],
      theme,
      () => {
        setTheme(theme)
        send("theme", { theme })
        palette.hidden = true
      },
      theme === "oled" ? "OLED" : theme[0].toUpperCase() + theme.slice(1)
    )
    if (t === theme) b.append(spacer(), icon("Check"))
    palette.append(b)
  }
}
document.addEventListener("mousedown", (e) => {
  if (!palette.contains(e.target as Node) && !themeButton.contains(e.target as Node))
    palette.hidden = true
})
function learn() {
  if (rail.querySelector(".lesson")) return closeRail()
  const lessons = {
    grid: [
      [
        "Navigate",
        "Type a cell address like D9 into the box beside ƒx and press Enter. Click any cell to edit it.",
      ],
      [
        "Compare a range",
        "Drag across several cells or Shift-click the last cell. The status bar shows the sum and average.",
      ],
      [
        "See the pattern",
        "Select a numeric column with a few values. Choose Chart to compare them side by side.",
      ],
      ["Calculate", 'Try =SUM(D2:D9) or =COUNTIF(D2:D9,">10") in a workbook. CSV values stay literal.'],
    ],
    write: [
      [
        "Start writing",
        "Click a paragraph and type. Enter adds a paragraph. Shift+Enter creates a line break.",
      ],
      [
        "Give it structure",
        "Choose a heading style to add the paragraph to your outline. Use the outline to jump between sections.",
      ],
      [
        "Emphasize",
        "Select words to apply bold, italic, underline, size or color. Use focus mode for a larger writing space.",
      ],
    ],
    slides: [
      [
        "Edit a slide",
        "Click text to rewrite it. Use the top grip to drag an object and the corner to resize it.",
      ],
      [
        "Build a sequence",
        "Add a slide or duplicate one. Use the arrows under the thumbnails to change the order.",
      ],
      [
        "Rehearse",
        "Choose Present to hide the tools. Switch slides with the arrow keys and press Escape to finish.",
      ],
    ],
  }
  const body = div(
    "lesson",
    el("small", "eyebrow", "Quick start"),
    el(
      "h2",
      "",
      kind === "grid" ? "Explore your data" : kind === "write" ? "Shape your story" : "Make it visual"
    )
  )
  lessons[kind].forEach(([title, detail], i) =>
    body.append(
      div(
        "step",
        el("b", "step-num", "0" + (i + 1)),
        div("", el("strong", "", title), el("p", "", detail))
      )
    )
  )
  if (kind === "grid")
    body.append(
      button(
        "FileSpreadsheet",
        "Practice workbook",
        () => command("practice"),
        "Create practice workbook",
        "primary"
      )
    )
  panel("Learn", body)
}
async function fileAction(action: "reload" | "download") {
  const root = document.getElementById("app")!
  root.inert = true
  root.setAttribute("aria-busy", "true")
  const before = status.textContent
  status.textContent = action === "reload" ? "Reloading…" : "Downloading…"
  try {
    const done = await request<boolean>(action, {})
    if (done) toast(action === "reload" ? "Reloaded from disk" : "Copy downloaded")
  } finally {
    if (status.textContent?.endsWith("…")) status.textContent = before
    root.inert = false
    root.removeAttribute("aria-busy")
  }
}
const header = div(
  "header",
  brand,
  mode,
  divider(),
  filename,
  spacer(),
  status,
  button("Undo2", "Undo", () => command("undo")),
  button("Redo2", "Redo", () => command("redo")),
  divider(),
  button("RotateCw", "Reload", () => fileAction("reload"), "Reload", "file-action"),
  button("Download", "Download", () => fileAction("download"), "Download", "file-action"),
  divider(),
  themeButton,
  button("GraduationCap", "Learn", learn, "Learn", "compact"),
  button("Save", "Save", () => command("save"), "Save", "primary compact"),
  palette
)
const area = div("workspace", div("main", bar, stage, foot), rail)
document.getElementById("app")!.append(header, area)
window.addEventListener("message", ({ data }) => {
  if (data.event === "theme") setTheme(data.theme)
  if (data.event === "saved") status.textContent = "Saved"
  if (data.event === "dirty") status.textContent = "Edited"
  if (data.event === "model") {
    const model = data.model as Model
    setTheme(data.theme)
    clear()
    document.body.dataset.kind = kind = model.kind
    filename.textContent = filename.title = data.file
    mode.textContent = { grid: "Sheets", write: "Write", slides: "Slides" }[kind]
    if (model.kind === "grid") sheets(model)
    if (model.kind === "write") write(model)
    if (model.kind === "slides") slides(model)
  }
})
window.addEventListener(
  "keydown",
  (e) => {
    if (e.key === "Escape") palette.hidden = true
    if ((e.metaKey || e.ctrlKey) && !e.altKey) {
      const cmd: Record<string, string> = { s: "save", z: e.shiftKey ? "redo" : "undo", y: "redo" }
      const action = cmd[e.key.toLowerCase()]
      if (action && !(e.shiftKey && action === "save")) {
        e.preventDefault()
        e.stopPropagation()
        command(action)
      }
    }
  },
  true
)
send("ready")
