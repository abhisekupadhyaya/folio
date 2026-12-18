import { color, drawingFill, mappedColors, paint, percent, themeColors, type Palette } from "./colors"
import { type Align, type Deck, type Shape, type TextSpan } from "./model"
import { attr, children, media, one, relatedPart, relations, xml, type Parts, type El } from "./xml"

export const unit = 12700
const num = (el: El | undefined, name: string, fallback = 0) => Number(attr(el, name, String(fallback)))
const coord = (el: El | undefined, name: string, fallback = 0) => num(el, name, fallback * unit) / unit
const visible = (el: El | undefined, key: string) => !["0", "false", "off"].includes(attr(el, key))
const placeholder = (shape: El) => one(one(children(shape)[0], "nvPr"), "ph")
const prop = (nodes: (El | undefined)[], name: string) => nodes.map((n) => attr(n, name)).find(Boolean)
const get = (node: El | undefined, ...tags: string[]) =>
  tags.reduce<El | undefined>((el, tag) => one(el, tag), node)
const tree = (root?: El) => get(root, "cSld", "spTree")

export type Space = { x: number; y: number; sx: number; sy: number }
export const normal: Space = { x: 0, y: 0, sx: 1, sy: 1 }
type Drawing = { node: El; space: Space; groupFill?: El }

// Use the same document order for reading and patching, including nested groups.
export function drawings(parent: El | undefined, space = normal, groupFill?: El): Drawing[] {
  const result: Drawing[] = []
  for (const node of children(parent)) {
    if (node.localName === "grpSp") {
      const pr = one(node, "grpSpPr"),
        xf = one(pr, "xfrm"),
        off = one(xf, "off"),
        ext = one(xf, "ext")
      const origin = one(xf, "chOff"),
        size = one(xf, "chExt")
      const sx = space.sx * (num(ext, "cx") / num(size, "cx") || 1),
        sy = space.sy * (num(ext, "cy") / num(size, "cy") || 1)
      const child = {
        sx,
        sy,
        x: space.x + coord(off, "x") * space.sx - coord(origin, "x") * sx,
        y: space.y + coord(off, "y") * space.sy - coord(origin, "y") * sy,
      }
      if (Number.isFinite(sx) && Number.isFinite(sy))
        result.push(...drawings(node, child, one(pr, "grpFill") ? groupFill : pr))
    } else if (
      ["sp", "pic", "cxnSp"].includes(node.localName!) ||
      (node.localName === "graphicFrame" && get(node, "graphic", "graphicData", "tbl"))
    )
      result.push({ node, space, groupFill })
  }
  return result
}

const presetClips: Record<string, string> = {
  triangle: "50% 0,100% 100%,0 100%",
  rtTriangle: "0 0,100% 100%,0 100%",
  diamond: "50% 0,100% 50%,50% 100%,0 50%",
  parallelogram: "20% 0,100% 0,80% 100%,0 100%",
  trapezoid: "0 0,100% 0,80% 100%,20% 100%",
  chevron: "0 0,85% 0,100% 50%,85% 100%,0 100%,15% 50%",
  rightArrow: "0 25%,76% 25%,76% 0,100% 50%,76% 100%,76% 75%,0 75%",
  leftArrow: "100% 25%,24% 25%,24% 0,0 50%,24% 100%,24% 75%,100% 75%",
  pentagon: "50% 0,100% 38%,81% 100%,19% 100%,0 38%",
  hexagon: "25% 0,75% 0,100% 50%,75% 100%,25% 100%,0 50%",
}
function clipping(pr: El | undefined, preset: string) {
  const path = get(pr, "custGeom", "pathLst", "path")
  if (path && num(path, "w") > 0 && num(path, "h") > 0) {
    const points = children(path)
      .map((e) => one(e, "pt"))
      .filter((e): e is El => !!e)
    if (points.length > 2 && points.every((pt) => Number.isFinite(num(pt, "x") + num(pt, "y"))))
      return (
        "polygon(" +
        points
          .map(
            (pt) =>
              (100 * num(pt, "x")) / num(path, "w") + "% " + (100 * num(pt, "y")) / num(path, "h") + "%"
          )
          .join(",") +
        ")"
      )
  }
  if (Object.hasOwn(presetClips, preset)) return "polygon(" + presetClips[preset] + ")"
}
function matchPlaceholder(root: El | undefined, ph: El | undefined, master = false) {
  if (!ph) return
  const byType = (p: El) => {
    const type = attr(p, "type", "obj")
    return type === "ctrTitle"
      ? "title"
      : ["obj", "subTitle", "chart", "tbl", "pic"].includes(type)
        ? "body"
        : type
  }
  return children(tree(root), "sp").find((el) => {
    const candidate = placeholder(el)
    return (
      candidate &&
      (master ? byType(ph) === byType(candidate) : attr(ph, "idx", "0") === attr(candidate, "idx", "0"))
    )
  })
}
class DrawingStyle {
  constructor(
    readonly palette: Palette,
    private formats?: El
  ) {}
  fromRef(ref: El | undefined) {
    if (!ref) return
    const idx = num(ref, "idx")
    if (!idx) return "transparent"
    const ph = color(ref, this.palette)
    const list = one(this.formats, idx >= 1001 ? "bgFillStyleLst" : "fillStyleLst")
    return drawingFill(children(list)[idx - (idx >= 1001 ? 1001 : 1)], this.palette, ph) ?? ph
  }
  fill(owners: El[], groupFill?: El) {
    for (const owner of owners) {
      const pr = one(owner, "spPr")
      const result =
        paint(one(pr, "grpFill") ? groupFill : pr, this.palette) ??
        this.fromRef(get(owner, "style", "fillRef"))
      if (result !== undefined) return result
    }
    return "transparent"
  }
  stroke(owners: El[]): Shape["stroke"] {
    for (const owner of owners) {
      const direct = get(owner, "spPr", "ln"),
        ref = get(owner, "style", "lnRef")
      if (!direct && (!ref || !num(ref, "idx"))) continue
      const source = children(one(this.formats, "lnStyleLst"), "ln")[num(ref, "idx") - 1]
      const ph = color(ref, this.palette)
      const value = paint(direct, this.palette, ph) ?? paint(source, this.palette, ph) ?? ph
      if (!value || value === "transparent") return
      const dash = attr(one(direct ?? source, "prstDash"), "val", "solid") !== "solid"
      return { color: value, width: coord(direct, "w", coord(source, "w", 1)), dash }
    }
  }
}
function readText(
  owners: El[],
  defaults: (El | undefined)[],
  palette: Palette,
  title: boolean,
  tableFont?: El
) {
  const body = one(owners[0], "txBody"),
    bodies = owners.map((owner) => one(owner, "txBody"))
  const properties = bodies.map((b) => one(b, "bodyPr"))
  const anchor = prop(properties, "anchor")
  const inset = ["tIns", "rIns", "bIns", "lIns"].map(
    (k, i) => Number(prop(properties, k) ?? (i % 2 ? 91440 : 45720)) / unit
  )
  const spans: TextSpan[] = []
  let text = "",
    align: Align = "left"
  const fontRef =
    owners.map((o) => color(get(o, "style", "fontRef"), palette)).find(Boolean) ??
    color(tableFont, palette)
  const fallback = fontRef ?? palette.get("tx1") ?? "#000000"
  for (const [index, para] of children(body, "p").entries()) {
    if (index) text += "\n"
    const pp = one(para, "pPr"),
      level = "lvl" + (num(pp, "lvl") + 1) + "pPr"
    const localStyles = [
      pp,
      ...bodies.flatMap((b) => [get(b, "lstStyle", level), get(b, "lstStyle", "defPPr")]),
    ]
    const styles = [...localStyles, ...defaults.flatMap((d) => [one(d, level), one(d, "defPPr")])]
    const alignment = prop(styles, "algn")
    if (!index) align = alignment === "ctr" ? "center" : alignment === "r" ? "right" : "left"
    const inherited = styles.map((style) => one(style, "defRPr"))
    for (const run of children(para)) {
      if (run.localName === "br") {
        text += "\n"
        continue
      }
      const chunk = one(run, "t")?.textContent
      if (!chunk) continue
      const chain = [one(run, "rPr"), ...inherited]
      // A shape's font reference takes priority over the master text defaults.
      const colors = chain.map((pr) => paint(pr, palette))
      const font =
        colors.slice(0, localStyles.length + 1).find(Boolean) ??
        fontRef ??
        colors.find(Boolean) ??
        fallback
      const size = Number(prop(chain, "sz")) / 100 || (title ? 36 : 20)
      const style = {
        start: text.length,
        end: text.length + chunk.length,
        color: font,
        size,
        bold: ["1", "true", "on"].includes(prop(chain, "b") ?? attr(tableFont, "b")),
        italic: ["1", "true", "on"].includes(prop(chain, "i") ?? ""),
        underline: !["", "none"].includes(prop(chain, "u") ?? ""),
        highlight: color(one(chain[0], "highlight"), palette),
      }
      spans.push(style)
      text += chunk
    }
  }
  const first = spans[0]
  return {
    text,
    align,
    anchor,
    inset,
    spans: spans.length > 1 || first?.underline || first?.highlight ? spans : undefined,
    size: first?.size ?? (title ? 36 : 20),
    color: first?.color ?? fallback,
    bold: first?.bold ?? false,
    italic: first?.italic ?? false,
  }
}

// Render table artwork as locked cells. Keep the original graphic frame intact on save.
function tableCells(
  table: El,
  styles: El | undefined,
  style: DrawingStyle,
  width: number,
  height: number
) {
  const props = one(table, "tblPr"),
    styleId = one(props, "tableStyleId")?.textContent ?? attr(styles, "def")
  const scheme =
    one(props, "tableStyle") ??
    children(styles, "tblStyle").find((el) => attr(el, "styleId") === styleId)
  const rows = children(table, "tr"),
    cols = children(one(table, "tblGrid"), "gridCol")
  const offsets = (items: El[], attrName: string, dimension: number) => {
    const pos = [0]
    for (const item of items) pos.push(pos.at(-1)! + Math.max(0, num(item, attrName)))
    const total = pos.at(-1)!
    return pos.map((n, i) => dimension * (total ? n / total : i / items.length))
  }
  const xs = offsets(cols, "w", width),
    ys = offsets(rows, "h", height)
  const on = (el: El | undefined, name: string) => ["1", "on", "true"].includes(attr(el, name))
  const cells: Shape[] = []
  for (const [r, row] of rows.entries()) {
    for (const [c, cell] of children(row, "tc").entries()) {
      if (c >= cols.length || on(cell, "hMerge") || on(cell, "vMerge")) continue
      const direct = one(cell, "tcPr")
      const regions = []
      if (r === 0 && on(props, "firstRow")) regions.push("firstRow")
      if (r === rows.length - 1 && on(props, "lastRow")) regions.push("lastRow")
      if (c === 0 && on(props, "firstCol")) regions.push("firstCol")
      if (c === cols.length - 1 && on(props, "lastCol")) regions.push("lastCol")
      if (on(props, "bandRow"))
        regions.push((r + Number(on(props, "firstRow"))) % 2 ? "band2H" : "band1H")
      if (on(props, "bandCol"))
        regions.push((c + Number(on(props, "firstCol"))) % 2 ? "band2V" : "band1V")
      regions.push("wholeTbl")
      const layers = regions.map((k) => one(scheme, k))
      const font = layers.map((n) => one(n, "tcTxStyle")).find(Boolean)
      const text = readText([cell], [], style.palette, false, font)
      const fill =
        paint(direct, style.palette) ??
        layers
          .map((n) => {
            const pr = one(n, "tcStyle")
            return paint(one(pr, "fill"), style.palette) ?? style.fromRef(one(pr, "fillRef"))
          })
          .find(Boolean) ??
        "transparent"
      const endCol = Math.min(c + Math.max(1, num(cell, "gridSpan", 1)), cols.length)
      const endRow = Math.min(r + Math.max(1, num(cell, "rowSpan", 1)), rows.length)
      cells.push({
        ...text,
        id: cells.length,
        kind: "rect",
        x: xs[c],
        y: ys[r],
        w: xs[endCol] - xs[c],
        h: ys[endRow] - ys[r],
        fill,
        anchor: attr(direct, "anchor", text.anchor),
        locked: true,
      })
    }
  }
  return cells
}

export class SlideReader {
  private roots = new Map<string, El>()
  private links = new Map<string, Map<string, string>>()
  private related = new Map<string, string | undefined>()
  constructor(
    private parts: Parts,
    private presentation: El,
    private deck: Deck
  ) {}
  private root(path?: string) {
    if (!path || !this.parts[path]) return
    if (!this.roots.has(path)) this.roots.set(path, xml(this.parts[path]))
    return this.roots.get(path)
  }
  private relation(path: string | undefined, type: string) {
    if (!path) return
    const key = path + ":" + type
    if (!this.related.has(key)) this.related.set(key, relatedPart(this.parts, path, type))
    return this.related.get(key)
  }
  private image(path: string, node?: El) {
    if (!node) return
    if (!this.links.has(path)) this.links.set(path, relations(this.parts, path))
    return media(this.parts, this.links.get(path)!, this.deck.media, node)
  }
  read(file: string, ref: number) {
    const slide = xml(this.parts[file])
    const layoutFile = this.relation(file, "slideLayout"),
      layout = this.root(layoutFile)
    const masterFile = this.relation(layoutFile, "slideMaster"),
      master = this.root(masterFile)
    const theme = this.root(
      this.relation(masterFile, "theme") ??
        this.relation("ppt/presentation.xml", "theme") ??
        "ppt/theme/theme1.xml"
    )
    const themeElements = one(theme, "themeElements")
    let base = themeColors(one(themeElements, "clrScheme")),
      formats = one(themeElements, "fmtScheme")
    for (const path of [layoutFile, file]) {
      const override = this.root(this.relation(path, "themeOverride"))
      if (override) {
        base = themeColors(one(override, "clrScheme"), base)
        formats = one(override, "fmtScheme") ?? formats
      }
    }
    const masterMap = one(master, "clrMap")
    let map = masterMap
    for (const level of [layout, slide]) {
      const override = one(level, "clrMapOvr")
      if (override) map = one(override, "overrideClrMapping") ?? masterMap
    }
    const palette = mappedColors(base, map),
      style = new DrawingStyle(palette, formats)
    const backgrounds = [
      { root: slide, path: file },
      { root: layout, path: layoutFile },
      { root: master, path: masterFile },
    ]
    let background = palette.get("bg1") ?? "#FFFFFF",
      backdrop: string | undefined
    for (const { root, path } of backgrounds) {
      const bg = get(root, "cSld", "bg")
      if (!bg || !path) continue
      backdrop = this.image(path, get(bg, "bgPr", "blipFill", "blip"))
      background = paint(one(bg, "bgPr"), palette) ?? style.fromRef(one(bg, "bgRef")) ?? background
      break
    }

    const shape = (
      { node, space, groupFill }: Drawing,
      id: number,
      path: string,
      locked = false
    ): Shape => {
      const ph = placeholder(node),
        layoutShape = matchPlaceholder(layout, ph),
        masterShape = matchPlaceholder(master, placeholder(layoutShape ?? node), true)
      const owners = [node, layoutShape, masterShape].filter((x): x is El => !!x)
      const type = attr(ph, "type", attr(placeholder(layoutShape ?? node), "type")),
        title = type.toLowerCase().includes("title")
      const defaults = [
        get(master, "txStyles", title ? "titleStyle" : ph ? "bodyStyle" : "otherStyle"),
        one(this.presentation, "defaultTextStyle"),
      ]
      const text = readText(owners, defaults, palette, title)
      const trans = one(node, "xfrm") ?? owners.map((o) => get(o, "spPr", "xfrm")).find(Boolean)
      const off = one(trans, "off"),
        ext = one(trans, "ext")
      const pr = one(node, "spPr"),
        preset = attr(one(pr, "prstGeom"), "prst")
      const blipFill = one(node, "blipFill") ?? one(pr, "blipFill")
      const image = this.image(path, one(blipFill, "blip"))
      const crop = one(blipFill, "srcRect")
      const imageCrop = crop ? ["l", "t", "r", "b"].map((k) => percent(attr(crop, k))) : undefined
      const stroke = style.stroke(owners)
      let x = space.x + space.sx * coord(off, "x", this.deck.width * 0.08),
        y = space.y + space.sy * coord(off, "y", this.deck.height * (title ? 0.12 : 0.42))
      let w = space.sx * coord(ext, "cx", this.deck.width * 0.84),
        h = space.sy * coord(ext, "cy", this.deck.height * 0.28)
      let rotate = num(trans, "rot") / 60000
      const table = get(node, "graphic", "graphicData", "tbl")
      if (table) {
        const styles = this.root(
          this.relation("ppt/presentation.xml", "tableStyles") ?? "ppt/tableStyles.xml"
        )
        return {
          id,
          ...text,
          kind: "rect",
          x,
          y,
          w,
          h,
          rotate,
          locked: true,
          fill: "transparent",
          table: tableCells(table, styles, style, w, h),
        }
      }
      const line = node.localName === "cxnSp" || preset === "line"
      if (line) {
        const length = Math.hypot(w, h)
        const inverted = (attr(trans, "flipV") === "1") !== (attr(trans, "flipH") === "1")
        rotate += (Math.atan2(inverted ? -h : h, w) * 180) / Math.PI
        x += (w - length) / 2
        y += h / 2
        w = length
        h = 0
      }
      return {
        id,
        ...text,
        kind:
          node.localName === "pic"
            ? "image"
            : preset === "ellipse"
              ? "ellipse"
              : text.text || !preset
                ? "text"
                : "rect",
        image,
        imageCrop,
        x,
        y,
        w,
        h,
        rotate,
        locked: locked || line,
        stroke,
        fill: line ? "transparent" : style.fill(owners, groupFill),
        radius: preset === "roundRect" ? "12%" : undefined,
        clip: clipping(pr, preset),
      }
    }
    const decorations: Shape[] = []
    if (visible(slide, "showMasterSp")) {
      for (const [root, path] of [
        [master, masterFile],
        [layout, layoutFile],
      ] as const) {
        if (!root || !path || (root === master && !visible(layout, "showMasterSp"))) continue
        for (const item of drawings(tree(root))) {
          if (!placeholder(item.node)) decorations.push(shape(item, -1, path, true))
        }
      }
    }
    const shapes = drawings(tree(slide)).map((d, id) => shape(d, id, file))
    return { ref, background, backdrop, decorations, shapes }
  }
}
