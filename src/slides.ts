import { type Changes, type Deck, type Shape, type Slide, mappedOffset } from "./model"
import {
  A,
  P,
  R,
  add,
  all,
  attr,
  children,
  one,
  relations,
  relId,
  relPath,
  remove,
  safeText,
  serialize,
  xml,
  type Parts,
  type El,
} from "./xml"

import { drawings, normal, SlideReader, unit } from "./slideStyles"
const path = "ppt/presentation.xml"
const coord = (el: El | undefined, name: string, fallback: number) =>
  Number(attr(el, name)) / unit || (el ? 0 : fallback)
function fill(el: El, color: string) {
  for (const tag of ["solidFill", "gradFill", "noFill", "pattFill", "blipFill", "grpFill"])
    remove(one(el, tag))
  const before =
    children(el).find((c) =>
      [
        "ln",
        "effectLst",
        "effectDag",
        "scene3d",
        "sp3d",
        "extLst",
        "latin",
        "ea",
        "cs",
        "sym",
        "hlinkClick",
        "highlight",
        "uLn",
        "uFill",
      ].includes(c.localName!)
    ) ?? null
  if (!color || color === "transparent") add(el, "a:noFill", {}, A, before)
  else {
    if (!/^#[a-f0-9]{6}([a-f0-9]{2})?$/i.test(color)) throw Error("Choose a solid Office color.")
    const value = add(add(el, "a:solidFill", {}, A, before), "a:srgbClr", { val: color.slice(1, 7) }, A)
    if (color.length === 9)
      add(value, "a:alpha", { val: Math.round((parseInt(color.slice(7), 16) * 100000) / 255) }, A)
  }
}
function setBody(el: El, shape: Shape, prior?: Shape) {
  const body = one(el, "txBody") ?? add(el, "p:txBody", {}, P)
  if (!one(body, "bodyPr"))
    add(body, "a:bodyPr", { lIns: 0, rIns: 0, bIns: 0, tIns: 0, wrap: "square" }, A)
  if (!one(body, "lstStyle") && !one(body, "p")) add(body, "a:lstStyle", {}, A)
  const lines = safeText(shape.text).split("\n")
  const paragraphs = children(body, "p")
  // Preserve soft breaks and their run properties when the line count is unchanged.
  const keepBreaks = paragraphs.reduce((n, p) => n + 1 + children(p, "br").length, 0) === lines.length
  if (!keepBreaks) for (const old of paragraphs.slice(lines.length)) remove(old)
  let index = 0,
    spanIndex = 0,
    lineStart = 0
  const editedSpans =
    shape.spans &&
    shape.spans.at(-1)?.end === shape.text.length &&
    shape.spans.length === prior?.spans?.length
      ? shape.spans
      : undefined
  for (let pi = 0; index < lines.length; pi++) {
    const p = paragraphs[pi] ?? add(body, "a:p", {}, A)
    const fresh = !prior || !paragraphs[pi]
    if (fresh || shape.align !== prior.align) {
      const pp = one(p, "pPr") ?? add(p, "a:pPr", {}, A, children(p)[0] ?? null)
      pp.setAttribute("algn", { left: "l", right: "r", center: "ctr" }[shape.align])
    }
    const groups: { runs: El[]; before?: El }[] = [{ runs: [] }]
    for (const child of children(p)) {
      if (child.localName === "br") {
        if (keepBreaks) {
          groups.at(-1)!.before = child
          groups.push({ runs: [] })
        } else remove(child)
      } else if (child.localName === "r" || child.localName === "fld") {
        groups.at(-1)!.runs.push(child)
      }
    }
    for (const { runs, before: boundary } of groups) {
      const line = lines[index++]
      if (!runs.length && line) runs.push(add(p, "a:r", {}, A, boundary ?? one(p, "endParaRPr") ?? null))
      const before = runs.map((r) => one(r, "t")?.textContent ?? "").join("")
      const map = mappedOffset(before, line)
      let offset = 0,
        from = 0
      for (const [i, run] of runs.entries()) {
        const t = one(run, "t") ?? add(run, "a:t", {}, A)
        const length = t.textContent?.length ?? 0
        offset += length
        const span = length ? editedSpans?.[spanIndex++] : undefined
        const end =
          span && span.end >= lineStart + from && span.end <= lineStart + line.length
            ? span.end - lineStart
            : map(offset)
        const to = i === runs.length - 1 ? line.length : Math.max(from, end)
        t.textContent = line.slice(from, to)
        from = to
        if (
          !fresh &&
          prior &&
          shape.color === prior.color &&
          shape.size === prior.size &&
          shape.bold === prior.bold &&
          shape.italic === prior.italic
        )
          continue
        const pr = one(run, "rPr") ?? add(run, "a:rPr", {}, A, t)
        if (fresh || shape.size !== prior?.size)
          pr.setAttribute("sz", String(Math.round(shape.size * 100)))
        if (fresh || shape.bold !== prior?.bold) pr.setAttribute("b", shape.bold ? "1" : "0")
        if (fresh || shape.italic !== prior?.italic) pr.setAttribute("i", shape.italic ? "1" : "0")
        if (fresh || shape.color !== prior?.color) fill(pr, shape.color)
        if (!prior) add(pr, "a:latin", { typeface: "Arial" }, A)
      }
      lineStart += line.length + 1
    }
  }
}
export class Slides {
  model: Deck
  private paths: string[] = []
  constructor(private parts: Parts) {
    const doc = xml(parts[path]),
      size = one(doc, "sldSz")
    this.model = {
      kind: "slides",
      width: coord(size, "cx", 960),
      height: coord(size, "cy", 540),
      media: {},
      slides: [],
    }
    const reader = new SlideReader(parts, doc, this.model)
    const links = relations(parts, path)
    for (const id of children(one(doc, "sldIdLst"), "sldId")) {
      const file = links.get(relId(id))!
      this.model.slides.push(reader.read(file, this.paths.length))
      this.paths.push(file)
    }
    if (!this.paths.length) throw Error("The presentation has no slides.")
  }
  save(changes: Changes) {
    const slides = changes.get("deck") as Slide[]
    if (!slides) return this.parts
    const parts = { ...this.parts }
    const doc = xml(parts[path]),
      list = one(doc, "sldIdLst")!,
      ids = children(list, "sldId"),
      links = xml(parts[relPath(path)]),
      types = xml(parts["[Content_Types].xml"])
    const used = new Set<number>()
    let nextId = Math.max(...ids.map((i) => Number(attr(i, "id")))) + 1
    ids.forEach(remove)
    for (const slide of slides) {
      const src = this.paths[slide.ref] ?? this.paths[0],
        base = this.model.slides[slide.ref]
      const extra = !base || used.has(slide.ref)
      used.add(slide.ref)
      let file = src
      let rels = xml(
        this.parts[relPath(src)] ??
          Buffer.from(
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>'
          )
      )
      const root = xml(this.parts[src]),
        content = one(root, "cSld")!,
        tree = one(content, "spTree")!
      if (extra) {
        // Start new pages with just the layout and shape tree, without copied notes or timing.
        while (
          parts["ppt/slides/slide" + nextId + ".xml"] ||
          children(links).some((l) => attr(l, "Id") === "rFolio" + nextId)
        )
          nextId++
        const target = "slides/slide" + nextId + ".xml",
          rid = "rFolio" + nextId
        file = "ppt/" + target
        add(links, "Relationship", { Id: rid, Type: R + "/slide", Target: target })
        add(list, "p:sldId", { id: nextId++, "r:id": rid }, P)
        add(types, "Override", {
          PartName: "/" + file,
          ContentType: "application/vnd.openxmlformats-officedocument.presentationml.slide+xml",
        })
        for (const rel of children(rels)) if (/notesSlide|comments/.test(attr(rel, "Type"))) remove(rel)
        if (!base) {
          for (const el of children(tree))
            if (!["nvGrpSpPr", "grpSpPr"].includes(el.localName!)) remove(el)
          for (const tag of ["transition", "timing", "extLst"]) remove(one(root, tag))
        }
      } else list.appendChild(ids[slide.ref])
      if (!extra && JSON.stringify(base) === JSON.stringify(slide)) continue
      if (base?.background !== slide.background) {
        remove(one(content, "bg"))
        const bg = add(content, "p:bg", {}, P, tree)
        fill(add(bg, "p:bgPr", {}, P), slide.background)
      }
      const source = drawings(tree),
        nodes = source.map((item) => item.node)
      const keep = new Set(slide.shapes.map((shape) => shape.id))
      nodes.forEach((el, id) => {
        if (!keep.has(id)) remove(el)
      })
      let n = Math.max(1, ...all(tree, "cNvPr").map((c) => Number(attr(c, "id"))))
      for (const shape of slide.shapes) {
        let el = nodes[shape.id]
        const prior = base?.shapes[shape.id]
        if (prior && JSON.stringify(shape) === JSON.stringify(prior)) continue
        if (!el) {
          const pic = shape.kind === "image"
          el = add(tree, pic ? "p:pic" : "p:sp", {}, P, one(tree, "extLst") ?? null)
          const nv = add(el, pic ? "p:nvPicPr" : "p:nvSpPr", {}, P)
          add(nv, "p:cNvPr", { id: ++n, name: "Object " + n }, P)
          add(nv, pic ? "p:cNvPicPr" : "p:cNvSpPr", {}, P)
          add(nv, "p:nvPr", {}, P)
          if (pic) {
            const match = /^data:image\/(png|jpeg);base64,([A-Za-z0-9+/=]+)$/.exec(shape.image ?? "")
            if (!match) throw Error("Only embedded PNG and JPEG images can be inserted.")
            const ext = match[1]
            let idx = 1
            while (
              parts["ppt/media/folio" + idx + "." + ext] ||
              children(rels).some((l) => attr(l, "Id") === "imgFolio" + idx)
            )
              idx++
            const target = "media/folio" + idx + "." + ext,
              rid = "imgFolio" + idx
            parts["ppt/" + target] = Buffer.from(match[2], "base64")
            if (!children(types, "Default").some((t) => attr(t, "Extension") === ext))
              add(types, "Default", { Extension: ext, ContentType: "image/" + ext })
            add(rels, "Relationship", { Id: rid, Type: R + "/image", Target: "../" + target })
            const blip = add(el, "p:blipFill", {}, P)
            add(blip, "a:blip", { "r:embed": rid }, A)
            add(add(blip, "a:stretch", {}, A), "a:fillRect", {}, A)
          }
          const geom = add(
            add(el, "p:spPr", {}, P),
            "a:prstGeom",
            { prst: shape.kind === "ellipse" ? "ellipse" : "rect" },
            A
          )
          add(geom, "a:avLst", {}, A)
        }
        const pr = one(el, "spPr") ?? add(el, "p:spPr", {}, P)
        if (!prior || (["x", "y", "w", "h"] as const).some((k) => prior[k] !== shape[k])) {
          const xfrm = one(pr, "xfrm") ?? add(pr, "a:xfrm", {}, A, children(pr)[0] ?? null)
          const off = one(xfrm, "off") ?? add(xfrm, "a:off", {}, A),
            ext = one(xfrm, "ext") ?? add(xfrm, "a:ext", {}, A)
          const space = source[shape.id]?.space ?? normal
          for (const [name, v] of [
            ["x", (shape.x - space.x) / space.sx],
            ["y", (shape.y - space.y) / space.sy],
          ] as const)
            off.setAttribute(name, String(Math.round(v * unit)))
          for (const [name, v] of [
            ["cx", shape.w / space.sx],
            ["cy", shape.h / space.sy],
          ] as const)
            ext.setAttribute(name, String(Math.round(v * unit)))
        }
        if (shape.kind !== "image") {
          if (prior?.fill !== shape.fill) fill(pr, shape.fill)
          if (
            !prior ||
            (["text", "size", "color", "bold", "italic", "align"] as const).some(
              (k) => prior[k] !== shape[k]
            )
          )
            setBody(el, shape, prior)
        }
      }
      parts[file] = serialize(root)
      parts[relPath(file)] = serialize(rels)
    }
    parts[path] = serialize(doc)
    parts[relPath(path)] = serialize(links)
    parts["[Content_Types].xml"] = serialize(types)
    return parts
  }
}
