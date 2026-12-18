import {
  ArrowDownAZ,
  ArrowUpAZ,
  AlignCenter,
  AlignLeft,
  AlignRight,
  Bold,
  ChartColumn,
  Check,
  ChevronDown,
  ChevronLeft,
  ChevronRight,
  Circle,
  Copy,
  CopyPlus,
  FileText,
  Filter,
  Focus,
  GraduationCap,
  GripHorizontal,
  Image,
  Italic,
  Moon,
  PanelLeft,
  PanelRight,
  Plus,
  Redo2,
  RotateCw,
  Download,
  Palette,
  Replace,
  Save,
  Search,
  Sheet,
  Sigma,
  Square,
  Sun,
  Trash2,
  Type,
  Underline,
  Undo2,
  X,
  Monitor,
  Contrast,
  Minus,
  FileSpreadsheet,
  Pin,
  ArrowRight,
  Play,
  ChevronUp,
} from "lucide"
import type { Patch } from "../src/model"
const icons = {
  ArrowDownAZ,
  ArrowUpAZ,
  AlignCenter,
  AlignLeft,
  AlignRight,
  Bold,
  ChartColumn,
  Check,
  ChevronDown,
  ChevronLeft,
  ChevronRight,
  Circle,
  Copy,
  CopyPlus,
  FileText,
  Filter,
  Focus,
  GraduationCap,
  GripHorizontal,
  Image,
  Italic,
  Moon,
  PanelLeft,
  PanelRight,
  Plus,
  Redo2,
  RotateCw,
  Download,
  Palette,
  Replace,
  Save,
  Search,
  Sheet,
  Sigma,
  Square,
  Sun,
  Trash2,
  Type,
  Underline,
  Undo2,
  X,
  Monitor,
  Contrast,
  Minus,
  FileSpreadsheet,
  Pin,
  ArrowRight,
  Play,
  ChevronUp,
}
export type Icon = keyof typeof icons
export function el<K extends keyof HTMLElementTagNameMap>(tag: K, cls = "", text = "") {
  const node = document.createElement(tag)
  if (cls) node.className = cls
  if (text) node.textContent = text
  return node
}
export const div = (cls = "", ...children: (Node | string)[]) => {
  const node = el("div", cls)
  node.append(...children)
  return node
}
export function icon(name: Icon, size = 16) {
  const create = (tag: string, attrs: Record<string, unknown>) => {
    const node = document.createElementNS("http://www.w3.org/2000/svg", tag)
    for (const [key, value] of Object.entries(attrs)) node.setAttribute(key, String(value))
    return node
  }
  const svg = create("svg", {
    width: size,
    height: size,
    viewBox: "0 0 24 24",
    fill: "none",
    stroke: "currentColor",
    "stroke-width": 1.8,
    "stroke-linecap": "round",
    "stroke-linejoin": "round",
    "aria-hidden": "true",
  })
  for (const [tag, attrs] of icons[name]) svg.append(create(tag, attrs))
  return svg
}
export function button(name: Icon | null, title: string, action: () => unknown, label = "", cls = "") {
  const node = el("button", cls)
  node.title = title
  node.setAttribute("aria-label", title)
  if (name) node.append(icon(name))
  if (label) node.append(el("span", "", label))
  node.onclick = () => {
    try {
      Promise.resolve(action()).catch(showError)
    } catch (e) {
      showError(e)
    }
  }
  return node
}
export const divider = () => div("divider")
export function input(label: string, value = "", type = "text") {
  const node = el("input")
  node.type = type
  node.title = label
  node.placeholder = label
  node.setAttribute("aria-label", label)
  node.value = value
  return node
}
export function select(
  label: string,
  options: Record<string, string>,
  value: string,
  change: (v: string) => void
) {
  const node = el("select")
  node.title = label
  node.setAttribute("aria-label", label)
  for (const [v, text] of Object.entries(options)) node.append(new Option(text, v))
  node.value = value
  node.onchange = () => change(node.value)
  return node
}
export const bar = div("toolbar"),
  stage = div("stage"),
  foot = div("footer"),
  rail = div("rail")
export const spacer = () => div("spacer")
export const status = el("span", "status")
export const lifetime = () => life.signal
let life = new AbortController()
export function clear() {
  life.abort()
  life = new AbortController()
  for (const n of [bar, stage, foot, rail]) n.replaceChildren()
  stage.className = "stage"
  closeRail()
}
export function closeRail() {
  rail.classList.remove("visible")
  rail.replaceChildren()
}
export function panel(title: string, ...children: Node[]) {
  rail.classList.add("visible")
  rail.replaceChildren(
    div("rail-head", el("strong", "", title), spacer(), button("X", "Close panel", closeRail)),
    ...children
  )
}
let timer: number
export function toast(text: string) {
  let node = document.querySelector(".toast")
  if (!node) {
    node = div("toast")
    node.setAttribute("role", "status")
    document.body.append(node)
  }
  node.textContent = text
  clearTimeout(timer)
  timer = window.setTimeout(() => node?.remove(), 3600)
}
export function showError(e: unknown) {
  toast(e instanceof Error ? e.message : String(e))
}
declare function acquireVsCodeApi(): { postMessage: (data: unknown) => void }
const vscode = acquireVsCodeApi()
export const send = (action: string, data: object = {}) => vscode.postMessage({ action, ...data })
export const command = (command: string) => send("command", { command })
export function edit(patch: Patch, label: string) {
  status.textContent = "Edited"
  send("edit", { patch, label })
}
let seq = 0
const jobs = new Map<number, { resolve: (v: any) => void; reject: (err: Error) => void }>()
export function request<T>(action: string, data: object) {
  return new Promise<T>((resolve, reject) => {
    jobs.set(++seq, { resolve, reject })
    send(action, { id: seq, ...data })
  })
}
window.addEventListener("message", ({ data }) => {
  if (data.reply) {
    const job = jobs.get(data.reply)
    jobs.delete(data.reply)
    if (data.error) job?.reject(Error(data.error))
    else job?.resolve(data.result)
  } else if (data.error) showError(data.error)
})
export function bindKey(handle: (e: KeyboardEvent) => void) {
  window.addEventListener("keydown", handle, { signal: lifetime() })
}
export function resize(node: HTMLElement, fn: () => void) {
  const observer = new ResizeObserver(fn)
  observer.observe(node)
  lifetime().addEventListener("abort", () => observer.disconnect())
}
export function copy(text: string) {
  const field = el("textarea", "clipboard")
  field.value = text
  document.body.append(field)
  field.select()
  const ok = document.execCommand("copy")
  field.remove()
  toast(ok ? "Copied to clipboard" : "Clipboard unavailable")
}
