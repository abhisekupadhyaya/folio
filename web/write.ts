import type { Writer, Paragraph, Run, Align, Patch } from "../src/model"
import {
  bar,
  stage,
  foot,
  el,
  div,
  button,
  divider,
  spacer,
  input,
  select,
  edit,
  bindKey,
  toast,
} from "./ui"

const title = (p: Paragraph) => p.runs.map((run) => run.text).join("")
const styles: Record<string, string> = {
  Normal: "Body",
  Title: "Title",
  Subtitle: "Subtitle",
  Heading1: "Heading 1",
  Heading2: "Heading 2",
  Heading3: "Heading 3",
  Quote: "Quote",
}
const sample = (runs: Run[], start: number, end = Infinity) => {
  let index = 0
  return runs.flatMap((run) => {
    const text = run.text.slice(Math.max(0, start - index), Math.max(0, end - index))
    index += run.text.length
    return text ? [{ ...run, text }] : []
  })
}
let lastId = 0
export function write(model: Writer) {
  const paragraphs = model.paragraphs
  const outline = div("outline"),
    paper = div("paper"),
    viewport = div("pages", paper)
  const nodes = new Map<number, HTMLElement>()
  let active = paragraphs.find((p) => p.id === lastId && !p.locked) ?? paragraphs.find((p) => !p.locked)
  let nextId = Math.min(-1, ...paragraphs.map((p) => p.id - 1)),
    zoom = 100,
    sel = [0, 0]
  stage.classList.add("writer")
  stage.append(outline, viewport)
  const words = el("span"),
    duration = el("span"),
    percent = el("span", "", "100%")
  function scale(delta: number) {
    zoom = Math.max(60, Math.min(175, zoom + delta))
    paper.style.zoom = String(zoom / 100)
    percent.textContent = zoom + "%"
  }
  foot.append(
    words,
    duration,
    spacer(),
    el("small", "badge", "DOCX"),
    button("Minus", "Zoom out", () => scale(-10)),
    percent,
    button("Plus", "Zoom in", () => scale(10))
  )
  function summary() {
    const count = paragraphs.reduce((n, p) => n + (title(p).match(/\S+/g)?.length ?? 0), 0)
    words.textContent = count.toLocaleString() + " words"
    duration.textContent = Math.ceil(count / 220) + " min read"
    outline.replaceChildren(el("small", "eyebrow", "Outline"))
    const headings = paragraphs.filter((p) => /^(Heading|Title)/i.test(p.style))
    if (!headings.length) outline.append(el("p", "", "Apply a heading style to add a section here."))
    for (const p of headings) {
      const b = button(
        null,
        title(p),
        () => nodes.get(p.id)?.scrollIntoView({ block: "center" }),
        title(p) || "Untitled"
      )
      b.style.paddingLeft = p.style === "Heading2" ? "23px" : "9px"
      outline.append(b)
    }
  }
  function render(p: Paragraph) {
    const node = nodes.get(p.id)!
    node.dataset.style = p.style
    node.style.textAlign = p.align
    const spans = p.runs.map((run, i) => {
      const s = el("span", "", run.text)
      if (run.bold) s.style.fontWeight = "bold"
      if (run.italic) s.style.fontStyle = "italic"
      if (run.underline) s.style.textDecoration = "underline"
      if (run.color) s.style.color = run.color
      if (run.size) s.style.fontSize = run.size + "pt"
      s.dataset.run = String(i)
      return s
    })
    node.replaceChildren(...spans)
    for (const img of p.images ?? []) {
      const image = el("img")
      image.src = model.media[img]
      image.alt = "Embedded image"
      node.append(image)
    }
  }
  function focus(p: Paragraph, offset = 0, end = offset) {
    const node = nodes.get(p.id)!
    node.focus({ preventScroll: true })
    const pos = (n: number): [Node, number] => {
      const walker = document.createTreeWalker(node, NodeFilter.SHOW_TEXT)
      for (let child = walker.nextNode(); child; child = walker.nextNode()) {
        const len = child.textContent?.length ?? 0
        if (n <= len) return [child, n]
        n -= len
      }
      return [node, node.childNodes.length]
    }
    const r = document.createRange()
    r.setStart(...pos(offset))
    r.setEnd(...pos(end))
    window.getSelection()?.removeAllRanges()
    window.getSelection()?.addRange(r)
    sel = [offset, end]
    lastId = p.id
    active = p
    updateTools()
  }
  function selection() {
    const node = active && nodes.get(active.id),
      s = window.getSelection()
    if (!node || !s?.rangeCount) return
    const r = s.getRangeAt(0)
    if (!node.contains(r.startContainer) || !node.contains(r.endContainer)) return
    const pre = r.cloneRange()
    pre.selectNodeContents(node)
    pre.setEnd(r.startContainer, r.startOffset)
    sel = [pre.toString().length, pre.toString().length + r.toString().length]
    updateTools()
  }
  function update(p: Paragraph) {
    edit([["p:" + p.id, p]], "Edit paragraph")
    summary()
  }
  function apply(change: Partial<Run>) {
    if (!active) return
    const [a, b] = sel[0] === sel[1] ? [0, Infinity] : sel
    const middle = sample(active.runs, a, b)
    active.runs = [
      ...sample(active.runs, 0, a),
      ...(middle.length ? middle : [{ text: "" }]).map((run) => ({ ...run, ...change })),
      ...sample(active.runs, b),
    ]
    render(active)
    update(active)
    focus(active, ...(sel as [number, number]))
  }
  function toggle(k: "bold" | "italic" | "underline") {
    if (active) apply({ [k]: !(sample(active.runs, sel[0])[0] ?? active.runs[0])?.[k] })
  }
  function block(change: Partial<Paragraph>) {
    if (!active) return
    Object.assign(active, change)
    render(active)
    update(active)
    focus(active, sel[0], sel[1])
  }
  const style = select("Paragraph style", styles, "Normal", (style) => block({ style }))
  const size = select(
    "Font size",
    Object.fromEntries([10, 11, 12, 14, 16, 18, 20, 24, 28, 32, 40, 48].map((n) => [n, n + " pt"])),
    "12",
    (v) => apply({ size: +v })
  )
  const color = input("Text color", "#477bc4", "color")
  color.onchange = () => apply({ color: color.value })
  const bold = button("Bold", "Bold", () => toggle("bold")),
    italic = button("Italic", "Italic", () => toggle("italic")),
    underline = button("Underline", "Underline", () => toggle("underline"))
  const alignments: Align[] = ["left", "center", "right"]
  const align = alignments.map((a, i) =>
    button((["AlignLeft", "AlignCenter", "AlignRight"] as const)[i], "Align " + a, () =>
      block({ align: a })
    )
  )
  function updateTools() {
    if (!active) return
    const run = sample(active.runs, sel[0])[0] ?? active.runs[0]
    style.value = styles[active.style] ? active.style : "Normal"
    size.value = String(run?.size ?? 12)
    color.value = run?.color ?? "#477bc4"
    bold.classList.toggle("active", !!run?.bold)
    italic.classList.toggle("active", !!run?.italic)
    underline.classList.toggle("active", !!run?.underline)
    align.forEach((b, i) => b.classList.toggle("active", active?.align === alignments[i]))
  }
  function addParagraph(split: boolean) {
    if (split && active?.table) return toast("Use Shift+Enter for a line break in a table cell.")
    const prev = active,
      index = prev ? paragraphs.indexOf(prev) : -1
    const tail = split && prev ? sample(prev.runs, sel[1]) : []
    const p: Paragraph = {
      id: nextId--,
      style: "Normal",
      align: "left",
      runs: tail.length ? tail : [{ text: "" }],
    }
    const patch: Patch = [["p:" + p.id, p]]
    if (split && prev) {
      prev.runs = sample(prev.runs, 0, sel[0])
      if (!prev.runs.length) prev.runs = [{ text: "" }]
      patch.push(["p:" + prev.id, prev])
    }
    paragraphs.splice(prev && !prev.table ? index + 1 : paragraphs.length, 0, p)
    patch.push(["order", paragraphs.map((p) => p.id)])
    edit(patch, "Insert paragraph")
    layout()
    focus(p)
    nodes.get(p.id)?.scrollIntoView({ block: "nearest" })
  }
  function join(p: Paragraph, e: KeyboardEvent) {
    const idx = paragraphs.indexOf(p),
      before = paragraphs[idx - 1]
    if (!before || before.table || p.table || before.locked) return
    e.preventDefault()
    const offset = title(before).length
    before.runs.push(...p.runs)
    paragraphs.splice(idx, 1)
    edit(
      [
        ["p:" + before.id, before],
        ["order", paragraphs.map((p) => p.id)],
      ],
      "Join paragraphs"
    )
    layout()
    focus(before, offset)
  }
  bar.append(
    button("PanelLeft", "Toggle outline", () => outline.classList.toggle("hide")),
    divider(),
    style,
    size,
    divider(),
    bold,
    italic,
    underline,
    color,
    divider(),
    ...align,
    divider(),
    button("Plus", "Insert paragraph", () => addParagraph(false), "Paragraph"),
    spacer(),
    button("Focus", "Focus mode", () => stage.classList.toggle("focus"), "Focus")
  )
  for (const b of bar.querySelectorAll("button")) b.onmousedown = (e) => e.preventDefault()
  function layout() {
    paper.replaceChildren()
    nodes.clear()
    const tables = new Map<string, HTMLElement>()
    for (const p of paragraphs) {
      let container: HTMLElement = paper
      if (p.table) {
        const ids = p.table.split(":")
        for (let i = 0; i < 3; i++) {
          const k = ids.slice(0, i + 1).join(":")
          if (!tables.has(k)) {
            const n = el((["table", "tr", "td"] as const)[i])
            tables.set(k, n)
            container.append(n)
          }
          container = tables.get(k)!
        }
      }
      const node = div("paragraph")
      nodes.set(p.id, node)
      container.append(node)
      node.contentEditable = p.locked ? "false" : "true"
      if (p.locked) {
        node.title = "Complex paragraph · preserved as read-only"
        node.classList.add("locked")
      }
      node.dataset.placeholder = p.locked ? "Embedded content" : "Start writing…"
      render(p)
      node.onfocus = () => {
        active = p
        lastId = p.id
        sel = [0, 0]
        updateTools()
      }
      node.onmouseup = node.onkeyup = selection
      node.onpaste = (e) => {
        e.preventDefault()
        document.execCommand("insertText", false, e.clipboardData?.getData("text/plain") ?? "")
      }
      node.ondrop = (e) => e.preventDefault()
      node.onbeforeinput = (e) => {
        if (e.inputType === "insertParagraph") {
          e.preventDefault()
          selection()
          addParagraph(true)
        } else if (e.inputType === "insertLineBreak") {
          e.preventDefault()
          selection()
          const offset = sel[0] + 1
          p.runs = [...sample(p.runs, 0, sel[0]), { text: "\n" }, ...sample(p.runs, sel[1])]
          render(p)
          update(p)
          focus(p, offset)
        }
      }
      node.onkeydown = (e) => {
        if (e.key === "Backspace") {
          selection()
          if (sel[0] === 0 && sel[1] === 0) join(p, e)
        }
      }
      node.oninput = () => {
        const runs: Run[] = []
        function collect(child: Node, source?: Run) {
          if (child.nodeType === 3) runs.push({ ...source, text: child.textContent ?? "" })
          if (child instanceof HTMLElement) {
            if (child.tagName === "BR" && node.innerText !== "\n") runs.push({ ...source, text: "\n" })
            for (const n of child.childNodes) collect(n, p.runs[Number(child.dataset.run)] ?? source)
          }
        }
        for (const child of node.childNodes) collect(child)
        p.runs = runs.length ? runs : [{ text: "" }]
        let i = 0
        for (const span of node.querySelectorAll<HTMLElement>("[data-run]"))
          if (span.textContent) span.dataset.run = String(i++)
        update(p)
        selection()
      }
    }
    summary()
  }
  bindKey((e) => {
    if (e.ctrlKey || e.metaKey) {
      const key = ({ b: "bold", i: "italic", u: "underline" } as const)[e.key as "b" | "i" | "u"]
      if (key) {
        e.preventDefault()
        toggle(key)
      }
    }
  })
  layout()
  updateTools()
}
