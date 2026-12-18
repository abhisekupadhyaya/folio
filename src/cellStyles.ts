import { excelTint, rgb, slots, themeColors, type Palette } from "./colors"
import { address, type CellStyle } from "./model"
import { attr, children, one, relatedPart, xml, type El, type Parts } from "./xml"
import { display, raw, type Datum } from "./formula"

const base = "000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF"
const indexed = (
  base +
  " " +
  base +
  " " +
  "800000 008000 000080 808000 800080 008080 C0C0C0 808080 9999FF 993366 FFFFCC CCFFFF 660066 FF8080 0066CC CCCCFF " +
  "000080 FF00FF FFFF00 00FFFF 800080 800000 008080 0000FF 00CCFF CCFFFF CCFFCC FFFF99 99CCFF FF99CC CC99FF FFCC99 " +
  "3366FF 33CCCC 99CC00 FFCC00 FF9900 FF6600 666699 969696 003366 339966 003300 333300 993300 993366 333399 333333 000000 FFFFFF"
).split(" ")
const on = (node?: El) => !!node && !["false", "0", "none"].includes(attr(node, "val"))
const book = "xl/workbook.xml"

export class WorkbookStyles {
  readonly palette: Palette
  readonly formats: CellStyle[] = []
  readonly differential: CellStyle[] = []
  private colors = indexed.slice()
  constructor(parts: Parts) {
    const theme = parts[relatedPart(parts, book, "theme") ?? "xl/theme/theme1.xml"]
    this.palette = themeColors(theme ? one(one(xml(theme), "themeElements"), "clrScheme") : undefined)
    const bytes = parts[relatedPart(parts, book, "styles") ?? "xl/styles.xml"]
    if (!bytes) return
    const styles = xml(bytes)
    children(one(one(styles, "colors"), "indexedColors"), "rgbColor").forEach((n, i) => {
      this.colors[i] = attr(n, "rgb").slice(-6)
    })
    const fonts = children(one(styles, "fonts"), "font"),
      fills = children(one(styles, "fills"), "fill"),
      borders = children(one(styles, "borders"), "border")
    const bases = children(one(styles, "cellStyleXfs"), "xf")
    for (const xf of children(one(styles, "cellXfs"), "xf")) {
      const base = bases[Number(attr(xf, "xfId"))]
      function id(name: string) {
        const flag = "apply" + name[0].toUpperCase() + name.slice(1)
        return Number(
          attr(
            ["0", "false"].includes(attr(xf, flag)) ? base : xf,
            name + "Id",
            attr(base, name + "Id", "0")
          )
        )
      }
      this.formats.push(this.style(fonts[id("font")], fills[id("fill")], borders[id("border")]))
    }
    for (const rule of children(one(styles, "dxfs"), "dxf")) {
      this.differential.push(this.style(one(rule, "font"), one(rule, "fill"), one(rule, "border"), true))
    }
  }
  private color(node?: El) {
    if (!node) return
    const hex = attr(node, "rgb"),
      theme = attr(node, "theme"),
      index = attr(node, "indexed")
    const value = hex
      ? rgb(hex.slice(-6))
      : theme
        ? this.palette.get(slots[Number(theme)])
        : index
          ? rgb(this.colors[Number(index)] ?? "")
          : undefined
    return value ? excelTint(value, Number(attr(node, "tint"))) : undefined
  }
  private style(font?: El, fill?: El, border?: El, conditional = false): CellStyle {
    const style: CellStyle = {}
    const color = this.color(one(font, "color"))
    if (color) style.color = color
    if (on(one(font, "b"))) style.fontWeight = "700"
    if (on(one(font, "i"))) style.fontStyle = "italic"
    const decorations = [
      on(one(font, "u")) ? "underline" : "",
      on(one(font, "strike")) ? "line-through" : "",
    ].filter(Boolean)
    if (decorations.length) style.textDecoration = decorations.join(" ")
    const pattern = one(fill, "patternFill"),
      kind = attr(pattern, "patternType")
    const fg = this.color(one(pattern, "fgColor")),
      bg = this.color(one(pattern, "bgColor"))
    if (conditional && bg) style.background = bg
    else if (kind === "solid" || (conditional && fg)) style.background = fg ?? bg ?? "#000000"
    else if (kind && kind !== "none" && fg) {
      const deg = kind.endsWith("Vertical")
        ? 90
        : kind.endsWith("Horizontal")
          ? 0
          : kind.endsWith("Down")
            ? 135
            : 45
      style.background =
        "repeating-linear-gradient(" + deg + "deg," + fg + " 0 1px," + (bg ?? "#FFFFFF") + " 1px 5px)"
    }
    const gradient = one(fill, "gradientFill")
    if (gradient) {
      const stops = children(gradient, "stop")
        .map((s) => {
          const value = this.color(one(s, "color"))
          return value ? value + " " + Number(attr(s, "position")) * 100 + "%" : ""
        })
        .filter(Boolean)
      if (stops.length >= 2)
        style.background =
          attr(gradient, "type") === "path"
            ? "radial-gradient(" + stops.join(",") + ")"
            : "linear-gradient(" +
              (90 + Number(attr(gradient, "degree"))) +
              "deg," +
              stops.join(",") +
              ")"
    }
    for (const side of ["top", "bottom", "left", "right"] as const) {
      const edge = one(border, side),
        line = attr(edge, "style")
      if (!line || line === "none") continue
      const width = line === "thick" || line === "double" ? 3 : line.startsWith("medium") ? 2 : 1
      const type =
        line === "double"
          ? "double"
          : line === "dotted"
            ? "dotted"
            : /dash/i.test(line)
              ? "dashed"
              : "solid"
      const key = (
        { top: "borderTop", bottom: "borderBottom", left: "borderLeft", right: "borderRight" } as const
      )[side]
      style[key] = width + "px " + type + " " + (this.color(one(edge, "color")) ?? "#000000")
    }
    return style
  }
}

type Rule = {
  priority: number
  stop: boolean
  apply: (r: number, c: number, v: string) => CellStyle | undefined
}
function condition(node: El): (value: string) => boolean {
  const type = attr(node, "type"),
    op = attr(node, "operator")
  const needle = attr(node, "text").toLowerCase()
  const args = children(node, "formula").map((n) => n.textContent?.trim() ?? "")
  const [a, b] = args.map(Number)
  return (value) => {
    const text = value.toLowerCase()
    switch (type) {
      case "containsText":
        return text.includes(needle)
      case "notContainsText":
        return !text.includes(needle)
      case "beginsWith":
        return text.startsWith(needle)
      case "endsWith":
        return text.endsWith(needle)
      case "containsBlanks":
        return !value.trim()
      case "notContainsBlanks":
        return !!value.trim()
      case "cellIs": {
        if (/^".*"$/.test(args[0])) {
          const match = text === args[0].slice(1, -1).replaceAll('""', '"').toLowerCase()
          return op === "equal" ? match : op === "notEqual" && !match
        }
        const n = Number(value)
        if (!value.trim() || !Number.isFinite(n) || !Number.isFinite(a)) return false
        switch (op) {
          case "equal":
            return n === a
          case "notEqual":
            return n !== a
          case "greaterThan":
            return n > a
          case "greaterThanOrEqual":
            return n >= a
          case "lessThan":
            return n < a
          case "lessThanOrEqual":
            return n <= a
          case "between":
            return n >= a && n <= b
          case "notBetween":
            return n < a || n > b
        }
      }
    }
    return false
  }
}

// Only style the requested viewport. Whole-column styles stay as intervals.
export class SheetStyles {
  private rows = new Map<number, number>()
  private cells = new Map<number, Map<number, number>>()
  private cols: { min: number; max: number; format: number }[] = []
  private rules: Rule[] = []
  constructor(
    private styles: WorkbookStyles,
    root: El
  ) {
    for (const col of children(one(root, "cols"), "col")) {
      if (col.hasAttribute("style"))
        this.cols.push({
          min: +attr(col, "min") - 1,
          max: +attr(col, "max") - 1,
          format: +attr(col, "style"),
        })
    }
    for (const group of children(root, "conditionalFormatting")) {
      const boxes = attr(group, "sqref")
        .split(/\s+/)
        .flatMap((ref) => {
          const [a, b = a] = ref.replaceAll("$", "").split(":")
          const start = address(a),
            end = address(b)
          return start && end ? [{ start, end }] : []
        })
      for (const node of children(group, "cfRule")) {
        if (!node.hasAttribute("dxfId")) continue
        const style = styles.differential[+attr(node, "dxfId")]
        if (!style) continue
        const matches = condition(node)
        this.rules.push({
          priority: +attr(node, "priority"),
          stop: attr(node, "stopIfTrue") === "1",
          apply: (r, c, v) =>
            boxes.some(({ start, end }) => r >= start.r && r <= end.r && c >= start.c && c <= end.c) &&
            matches(v)
              ? style
              : undefined,
        })
      }
    }
    this.rules.sort((a, b) => a.priority - b.priority)
  }
  row(r: number, node: El) {
    if (node.hasAttribute("s")) this.rows.set(r, +attr(node, "s"))
  }
  cell(r: number, c: number, node: El) {
    if (!node.hasAttribute("s")) return
    const cells = this.cells.get(r) ?? new Map<number, number>()
    cells.set(c, +attr(node, "s"))
    this.cells.set(r, cells)
  }
  decorate(r: number, c: number, datum: Datum): Datum {
    const index =
      this.cells.get(r)?.get(c) ??
      this.rows.get(r) ??
      this.cols.find((range) => c >= range.min && c <= range.max)?.format
    let style = index ? this.styles.formats[index] : undefined
    let override: CellStyle | undefined
    for (const rule of this.rules) {
      const extra = rule.apply(r, c, display(datum))
      if (!extra) continue
      override = { ...extra, ...override }
      if (rule.stop) break
    }
    if (override) style = { ...style, ...override }
    if (!style) return datum
    if (datum && typeof datum === "object") return { ...datum, style }
    return { raw: raw(datum), display: display(datum), style }
  }
}
