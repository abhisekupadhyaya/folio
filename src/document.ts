import { type Changes, type Writer, type Paragraph, type Run, type Align } from "./model"
import {
  add,
  all,
  children,
  one,
  media,
  relations,
  remove,
  safeText,
  serialize,
  xml,
  W,
  type Parts,
  type El,
} from "./xml"

const path = "word/document.xml"
const val = (el?: El) => el?.getAttributeNS(W, "val") ?? ""
const enabled = (el?: El) => !!el && !["false", "0", "none", "off"].includes(val(el))
const setting = (p: El, tag: string, v: string) => add(p, "w:" + tag, { "w:val": v }, W)
function readRun(el: El): Run {
  const pr = one(el, "rPr")
  const color = val(one(pr, "color"))
  return {
    text: children(el)
      .map((n) =>
        n.localName === "t"
          ? n.textContent
          : n.localName === "tab"
            ? "\t"
            : n.localName === "br"
              ? "\n"
              : ""
      )
      .join(""),
    bold: enabled(one(pr, "b")),
    italic: enabled(one(pr, "i")),
    underline: enabled(one(pr, "u")),
    size: Number(val(one(pr, "sz"))) / 2 || undefined,
    color: /^[a-f0-9]{6}$/i.test(color) ? "#" + color : undefined,
  }
}
function writeRun(p: El, r: Run, source?: El) {
  const el = add(p, "w:r", {}, W)
  const old = one(source, "rPr")
  const pr = old ? (el.appendChild(old.cloneNode(true) as El) as El) : add(el, "w:rPr", {}, W)
  for (const tag of ["b", "i", "u", "sz", "color"]) remove(one(pr, tag))
  if (r.bold) setting(pr, "b", "1")
  if (r.italic) setting(pr, "i", "1")
  if (r.color) setting(pr, "color", r.color.slice(1))
  if (r.size) setting(pr, "sz", String(Math.round(r.size * 2)))
  if (r.underline) setting(pr, "u", "single")
  for (const part of safeText(r.text).split(/([\n\t])/)) {
    if (part === "\n" || part === "\t") add(el, part === "\n" ? "w:br" : "w:tab", {}, W)
    else if (part) {
      const t = add(el, "w:t", {}, W)
      t.setAttributeNS("http://www.w3.org/XML/1998/namespace", "xml:space", "preserve")
      t.textContent = part
    }
  }
}
export class DocumentFile {
  model: Writer = { kind: "write", media: {}, paragraphs: [] }
  constructor(private parts: Parts) {
    const settings = parts["word/settings.xml"]
    if (settings) {
      const config = xml(settings)
      if (one(config, "documentProtection") || one(config, "trackRevisions"))
        throw Error("Protected documents and active tracked changes are unsupported.")
    }
    const body = one(xml(parts[path]), "body")!
    const links = relations(parts, path)
    const nodes = all(body, "p")
    const tables = new Map<El, number>()
    this.model.paragraphs = nodes.map((node, id) => {
      const pr = one(node, "pPr")
      const runs = all(node, "r")
        .map(readRun)
        .filter((r) => r.text)
      const images = all(node, "blip")
        .map((b) => media(parts, links, this.model.media, b))
        .filter((id): id is string => !!id)
      const parent = node.parentNode as El
      let table: string | undefined
      if (parent.localName === "tc") {
        const tr = parent.parentNode as El,
          tbl = tr.parentNode as El
        if (!tables.has(tbl)) tables.set(tbl, tables.size)
        table = [
          tables.get(tbl),
          children(tbl, "tr").indexOf(tr),
          children(tr, "tc").indexOf(parent),
        ].join(":")
      }
      const locked =
        (!table && parent !== body) ||
        children(node).some((el) => !["pPr", "r", "proofErr"].includes(el.localName!)) ||
        children(node, "r").some((run) =>
          children(run).some((x) => !["rPr", "t", "br", "tab"].includes(x.localName!))
        )
      return {
        id,
        table,
        style: val(one(pr, "pStyle")) || "Normal",
        align: (val(one(pr, "jc")) || "left") as Align,
        runs: runs.length ? runs : [{ text: "" }],
        images,
        locked,
      }
    })
  }
  view(changes: Changes): Writer {
    const base = this.model.paragraphs
    const ids = (changes.get("order") as number[]) ?? base.map((p) => p.id)
    return {
      ...this.model,
      paragraphs: ids.map((id) => (changes.get("p:" + id) as Paragraph) ?? base[id]),
    }
  }
  save(changes: Changes) {
    if (!changes.size) return this.parts
    const doc = xml(this.parts[path]),
      body = one(doc, "body")!,
      nodes = all(body, "p")
    const content = this.view(changes).paragraphs
    const ids = new Set(content.map((p) => p.id))
    for (const old of this.model.paragraphs) {
      if (!ids.has(old.id) && !old.table && !old.locked) remove(nodes[old.id])
    }
    let next: El | null = one(body, "sectPr") ?? null
    for (const p of [...content].reverse()) {
      const old = this.model.paragraphs[p.id]
      let node = nodes[p.id]
      if (!node) node = add(body, "w:p", {}, W, next)
      if (node.parentNode === body) next = node
      else if (old?.table) next = node.parentNode!.parentNode!.parentNode as El
      if (old?.locked || !changes.has("p:" + p.id)) continue
      const pr = one(node, "pPr") ?? add(node, "w:pPr", {}, W, children(node)[0] ?? null)
      if (old?.style !== p.style) {
        remove(one(pr, "pStyle"))
        add(pr, "w:pStyle", { "w:val": p.style }, W, children(pr)[0] ?? null)
      }
      if (p.align !== old?.align) {
        remove(one(pr, "jc"))
        setting(pr, "jc", p.align)
      }
      const original = children(node, "r")
      original.forEach(remove)
      children(node, "proofErr").forEach(remove)
      p.runs.forEach((r, i) => writeRun(node, r, original[i]))
    }
    return { ...this.parts, [path]: serialize(doc) }
  }
}
