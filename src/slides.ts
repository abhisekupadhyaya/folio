import { type Changes, type Deck, type Shape, type Slide, type Align } from "./model"
import {
  A,
  P,
  R,
  add,
  all,
  attr,
  children,
  one,
  media,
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

const path = "ppt/presentation.xml",
  unit = 12700
const coord = (el: El | undefined, name: string, fallback: number) =>
  Number(attr(el, name)) / unit || (el ? 0 : fallback)
const rgb = (el?: El, defaultColor = "transparent") => {
  const color = attr(one(one(el, "solidFill"), "srgbClr"), "val")
  return /^[a-f\d]{6}$/i.test(color) ? "#" + color : defaultColor
}
function fill(el: El, color: string) {
  for (const tag of ["solidFill", "gradFill", "noFill", "pattFill", "blipFill"]) remove(one(el, tag))
  const before =
    children(el).find((c) =>
      ["ln", "effectLst", "effectDag", "scene3d", "sp3d", "extLst"].includes(c.localName!)
    ) ?? null
  if (!color || color === "transparent") add(el, "a:noFill", {}, A, before)
  else add(add(el, "a:solidFill", {}, A, before), "a:srgbClr", { val: color.slice(1) }, A)
}
function setBody(el: El, shape: Shape) {
  const body = one(el, "txBody") ?? add(el, "p:txBody", {}, P)
  children(body).forEach(remove)
  add(body, "a:bodyPr", { lIns: 0, rIns: 0, bIns: 0, tIns: 0, wrap: "square" }, A)
  add(body, "a:lstStyle", {}, A)
  for (const line of safeText(shape.text).split("\n")) {
    const p = add(body, "a:p", {}, A)
    add(p, "a:pPr", { algn: { left: "l", right: "r", center: "ctr" }[shape.align] }, A)
    const r = add(p, "a:r", {}, A)
    const pr = add(r, "a:rPr", { sz: Math.round(shape.size * 100), b: +shape.bold, i: +shape.italic }, A)
    fill(pr, shape.color)
    add(pr, "a:latin", { typeface: "Arial" }, A)
    add(r, "a:t", {}, A).textContent = line
  }
}
const elements = (tree: El) => children(tree).filter((x) => ["sp", "pic"].includes(x.localName!))
export class Slides {
  model: Deck
  private paths: string[] = []
  constructor(private parts: Parts) {
    const doc = xml(parts[path]),
      size = one(doc, "sldSz")
    const { width, height } = (this.model = {
      kind: "slides",
      width: coord(size, "cx", 960),
      height: coord(size, "cy", 540),
      media: {},
      slides: [],
    } as Deck)
    const links = relations(parts, path)
    for (const id of children(one(doc, "sldIdLst"), "sldId")) {
      const file = links.get(relId(id))!
      const slide = one(xml(parts[file]), "cSld")!,
        tree = one(slide, "spTree")!,
        rels = relations(parts, file)
      const shapes: Shape[] = elements(tree).map((el, id) => {
        const pr = one(el, "spPr"),
          trans = one(pr, "xfrm"),
          off = one(trans, "off"),
          ext = one(trans, "ext")
        const body = one(el, "txBody"),
          run = all(body, "rPr")[0],
          title = attr(all(el, "ph")[0], "type").toLowerCase().includes("title")
        const preset = attr(one(pr, "prstGeom"), "prst"),
          image = media(parts, rels, this.model.media, all(el, "blip")[0])
        const align = attr(all(body, "pPr")[0], "algn")
        const text = children(body, "p")
          .map((p) =>
            all(p, "t")
              .map((t) => t.textContent)
              .join("")
          )
          .join("\n")
        return {
          id,
          kind:
            el.localName === "pic"
              ? "image"
              : preset === "ellipse"
                ? "ellipse"
                : text || !preset
                  ? "text"
                  : "rect",
          image,
          x: coord(off, "x", width * 0.08),
          y: coord(off, "y", height * (title ? 0.12 : 0.42)),
          w: coord(ext, "cx", width * 0.84),
          h: coord(ext, "cy", height * 0.28),
          text,
          size: Number(attr(run, "sz")) / 100 || (title ? 36 : 20),
          bold: attr(run, "b") === "1",
          italic: attr(run, "i") === "1",
          align: (align === "ctr" ? "center" : align === "r" ? "right" : "left") as Align,
          fill: rgb(pr),
          color: rgb(run, "#172037"),
        }
      })
      this.model.slides.push({
        ref: this.paths.length,
        background: rgb(one(one(slide, "bg"), "bgPr"), "#ffffff"),
        shapes,
      })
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
      const nodes = elements(tree)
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
          for (const [name, v] of [
            ["x", shape.x],
            ["y", shape.y],
          ] as const)
            off.setAttribute(name, String(Math.round(v * unit)))
          for (const [name, v] of [
            ["cx", shape.w],
            ["cy", shape.h],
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
            setBody(el, shape)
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
