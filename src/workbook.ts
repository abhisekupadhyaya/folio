import { calculate } from "./formula"
import { address, letter, type Changes, type Grid } from "./model"
import {
  add,
  all,
  attr,
  children,
  one,
  relations,
  relId,
  remove,
  safeText,
  serialize,
  xml,
  type Parts,
  type El,
} from "./xml"

const book = "xl/workbook.xml"
const text = (el: El) =>
  all(el, "t")
    .map((t) => t.textContent)
    .join("")
export class Workbook {
  model: Grid = { kind: "grid", sheets: [] }
  private paths: string[] = []
  private data: Map<number, string[]>[] = []
  constructor(private parts: Parts) {
    const root = xml(parts[book]),
      links = relations(parts, book)
    if (one(root, "workbookProtection")?.attributes.length)
      throw Error("Protected workbooks are unsupported.")
    const strings = parts["xl/sharedStrings.xml"]
      ? all(xml(parts["xl/sharedStrings.xml"]), "si").map(text)
      : []
    let budget = 0
    for (const sheet of children(one(root, "sheets"), "sheet")) {
      const path = links.get(relId(sheet))
      if (!path || !path.includes("worksheets/") || attr(sheet, "state").includes("idden")) continue
      budget += parts[path].length
      if (budget > 24 * 1024 * 1024)
        throw Error("Workbook XML exceeds 24 MiB. Export large sheets as CSV for streaming.")
      const doc = xml(parts[path])
      if (one(doc, "sheetProtection")) throw Error("This sheet is protected.")
      const rows = new Map<number, string[]>()
      let height = 0,
        width = 0
      for (const row of children(one(doc, "sheetData"), "row")) {
        const r = Number(attr(row, "r")) - 1,
          values: string[] = []
        if (!Number.isInteger(r) || r < 0 || r >= 1048576) throw Error("Invalid worksheet row.")
        for (const cell of children(row, "c")) {
          const ref = address(attr(cell, "r"))
          if (!ref || ref.c >= 16384) throw Error("Invalid worksheet cell.")
          const v = one(cell, "v")?.textContent ?? "",
            t = attr(cell, "t"),
            f = one(cell, "f")?.textContent
          const value = f
            ? "=" + f
            : t === "s"
              ? (strings[Number(v)] ?? "")
              : t === "inlineStr"
                ? text(cell)
                : t === "b"
                  ? v === "1"
                    ? "TRUE"
                    : "FALSE"
                  : v
          values[ref.c] = !f && value.startsWith("=") ? "'" + value : value
        }
        if (values.length) {
          rows.set(r, values)
          height = Math.max(height, r + 1)
          width = Math.max(width, values.length)
        }
      }
      this.paths.push(path)
      this.data.push(rows)
      this.model.sheets.push({ name: attr(sheet, "name"), rows: height, cols: width })
    }
    if (!this.paths.length) throw Error("No visible worksheets found.")
  }
  row(s: number, r: number) {
    return this.data[s]?.get(r) ?? []
  }
  save(changes: Changes) {
    const parts = { ...this.parts }
    this.paths.forEach((path, s) => {
      const edits = [...changes].filter(([key]) => key.startsWith(s + ":"))
      if (!edits.length) return
      const root = xml(parts[path]),
        data = one(root, "sheetData")!
      const rows = new Map(children(data, "row").map((row) => [Number(attr(row, "r")) - 1, row]))
      let { rows: height, cols: width } = this.model.sheets[s]
      for (const [key, value] of edits) {
        const [, r, c] = key.split(":").map(Number),
          ref = letter(c) + (r + 1)
        let row = rows.get(r)
        if (!row) {
          row = add(
            data,
            "row",
            { r: r + 1 },
            data.namespaceURI,
            [...rows].filter(([n]) => n > r).sort((a, b) => a[0] - b[0])[0]?.[1] ?? null
          )
          rows.set(r, row)
        }
        const cells = children(row, "c")
        let cell = cells.find((el) => attr(el, "r") === ref)
        if (!cell)
          cell = add(
            row,
            "c",
            { r: ref },
            row.namespaceURI,
            cells.find((el) => address(attr(el, "r"))!.c > c) ?? one(row, "extLst") ?? null
          )
        const formula = one(cell, "f")
        if (formula && attr(formula, "t", "normal") !== "normal")
          throw Error("Editing shared or array formulas is unsupported at " + ref)
        for (const tag of ["f", "v", "is"]) remove(one(cell, tag))
        cell.removeAttribute("t")
        const v = safeText(String(value))
        if (v.length > 32767) throw Error("Excel cells are limited to 32,767 characters.")
        const child = (tag: string) => add(cell, tag, {}, cell.namespaceURI, one(cell, "extLst") ?? null)
        if (v.startsWith("=")) {
          if (calculate(v, () => "", { left: 100000 }, 0, true) !== "ok")
            throw Error(
              "Unsupported formula at " + ref + ". Prefix text with a single quote to keep it literal."
            )
          child("f").textContent = v.slice(1)
        } else if (/^-?(0|[1-9]\d*)(\.\d+)?$/.test(v) && v.replace(/[.-]/g, "").length <= 15) {
          child("v").textContent = v
        } else if (v) {
          cell.setAttribute("t", "inlineStr")
          const t = add(child("is"), "t")
          t.setAttributeNS("http://www.w3.org/XML/1998/namespace", "xml:space", "preserve")
          t.textContent = v.replace(/^'/, "")
        }
        height = Math.max(height, r + 1)
        width = Math.max(width, c + 1)
      }
      one(root, "dimension")?.setAttribute("ref", "A1:" + letter(width - 1) + height)
      parts[path] = serialize(root)
    })
    if (changes.size) {
      const root = xml(parts[book])
      const calc = one(root, "calcPr") ?? add(root, "calcPr")
      calc.setAttribute("fullCalcOnLoad", "1")
      calc.setAttribute("forceFullCalc", "1")
      parts[book] = serialize(root)
      if (parts["xl/calcChain.xml"]) {
        delete parts["xl/calcChain.xml"]
        for (const path of ["xl/_rels/workbook.xml.rels", "[Content_Types].xml"]) {
          const doc = xml(parts[path])
          for (const el of children(doc))
            if ((attr(el, "PartName") + attr(el, "Target")).endsWith("calcChain.xml")) remove(el)
          parts[path] = serialize(doc)
        }
      }
    }
    return parts
  }
}
