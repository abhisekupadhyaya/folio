import { excelFormula, translateFormula } from "./formula"
import { WorkbookStyles, SheetStyles } from "./cellStyles"
import { Calculator, format } from "./calculation"
import { address, key, letter, type Changes, type Grid } from "./model"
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
  readonly styles: SheetStyles[] = []
  private paths: string[] = []
  private data: Map<number, string[]>[] = []
  private externalCount = 0
  private types = new Map<string, string>()
  private cache = new Map<string, string>()
  private formulas = new Set<number>()
  private names = new Map<string, number>()
  constructor(private parts: Parts) {
    const root = xml(parts[book]),
      links = relations(parts, book)
    if (one(root, "workbookProtection")?.attributes.length)
      throw Error("Protected workbooks are unsupported.")
    this.externalCount = children(one(root, "externalReferences"), "externalReference").length
    const strings = parts["xl/sharedStrings.xml"]
      ? all(xml(parts["xl/sharedStrings.xml"]), "si").map(text)
      : []
    const visuals = new WorkbookStyles(parts)
    this.model.workbookStyle = { background: "#FFFFFF", color: "#000000", ...visuals.formats[0] }
    let budget = 0
    for (const sheet of children(one(root, "sheets"), "sheet")) {
      const path = links.get(relId(sheet))
      if (!path || !path.includes("worksheets/") || attr(sheet, "state").includes("idden")) continue
      budget += parts[path].length
      if (budget > 24 * 1024 * 1024)
        throw Error("Workbook XML exceeds 24 MiB. Export large sheets as CSV for streaming.")
      const doc = xml(parts[path])
      if (one(doc, "sheetProtection")) throw Error("This sheet is protected.")
      const styles = new SheetStyles(visuals, doc)
      this.styles.push(styles)
      const rows = new Map<number, string[]>()
      const s = this.paths.length
      this.names.set(attr(sheet, "name").toUpperCase(), s)
      const masters = new Map<string, { r: number; c: number; formula: string }>()
      const followers: { r: number; c: number; group: string }[] = []
      let height = 0,
        width = 0
      for (const row of children(one(doc, "sheetData"), "row")) {
        const r = Number(attr(row, "r")) - 1,
          values: string[] = []
        if (!Number.isInteger(r) || r < 0 || r >= 1048576) throw Error("Invalid worksheet row.")
        styles.row(r, row)
        for (const cell of children(row, "c")) {
          const ref = address(attr(cell, "r"))
          if (!ref || ref.c >= 16384) throw Error("Invalid worksheet cell.")
          styles.cell(r, ref.c, cell)
          const v = one(cell, "v")?.textContent ?? "",
            t = attr(cell, "t"),
            node = one(cell, "f"),
            f = node?.textContent
          const id = key(s, r, ref.c)
          if (node) {
            this.formulas.add(s)
            if (v !== "") this.cache.set(id, t === "b" ? (v === "1" ? "TRUE" : "FALSE") : v)
            if (attr(node, "t") === "shared") {
              const group = attr(node, "si")
              if (f) masters.set(group, { r, c: ref.c, formula: "=" + f })
              else followers.push({ r, c: ref.c, group })
            }
          } else if (t && t !== "n") this.types.set(id, t)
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
      for (const { r, c, group } of followers) {
        const parent = masters.get(group)
        if (parent) rows.get(r)![c] = translateFormula(parent.formula, r - parent.r, c - parent.c)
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
  // A copied formula may carry a redundant workbook index. Never redirect
  // an actual external link to a local sheet which happens to share its name.
  private resolve(name: string) {
    const match = /^\[(0|1)\](.+)$/.exec(name)
    if (match && Number(match[1]) === 1 && this.externalCount > 0) return name
    if (match && this.names.has(match[2].toUpperCase())) return match[2]
    return name
  }
  calculator(changes: Changes) {
    const sheets = this.model.sheets.map((sheet) => ({ ...sheet }))
    for (const id of changes.keys()) {
      const [s, r] = id.split(":").map(Number)
      sheets[s].rows = Math.max(sheets[s].rows, r + 1)
    }
    return new Calculator({
      sheets,
      sheetIndex: (name) => this.names.get(this.resolve(name).toUpperCase()) ?? -1,
      read: (s, r, c) => (changes.get(key(s, r, c)) as string) ?? this.data[s].get(r)?.[c] ?? "",
      type: (s, r, c) => (changes.has(key(s, r, c)) ? "" : (this.types.get(key(s, r, c)) ?? "")),
      stored: (s, r, c) => (changes.has(key(s, r, c)) ? undefined : this.cache.get(key(s, r, c))),
    })
  }
  save(changes: Changes) {
    if (!changes.size) return this.parts
    const calc = this.calculator(changes)
    const parts = { ...this.parts }
    this.paths.forEach((path, s) => {
      const edits = [...changes].filter(([key]) => key.startsWith(s + ":"))
      if (!edits.length && !this.formulas.has(s)) return
      const root = xml(parts[path]),
        data = one(root, "sheetData")!
      const rows = new Map(children(data, "row").map((row) => [Number(attr(row, "r")) - 1, row]))
      let { rows: height, cols: width } = this.model.sheets[s]
      for (const [id, value] of edits) {
        const [, r, c] = id.split(":").map(Number),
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
          try {
            child("f").textContent = excelFormula(v, (name) => {
              const resolved = this.resolve(name)
              if (!this.names.has(resolved.toUpperCase()))
                throw Error("Choose a worksheet in this workbook.")
              return resolved
            })
          } catch (error) {
            throw Error(
              "Unsupported formula at " +
                this.model.sheets[s].name +
                "!" +
                ref +
                ". " +
                (error as Error).message
            )
          }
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
      // Recalculate dependent sheets too. A cached <v> matters to readers
      // which show workbook values without running their own calculation engine.
      for (const node of all(data, "f")) {
        const cell = node.parentNode as El
        const pos = address(attr(cell, "r"))
        if (!pos || !["normal", "shared"].includes(attr(node, "t", "normal"))) continue
        const { r, c } = pos
        const input = (changes.get(key(s, r, c)) as string) ?? this.data[s].get(r)?.[c]
        if (!input?.startsWith("=")) continue
        const { value, issue } = calc.result(s, r, c, input)
        if (issue && !issue.cacheable) continue
        if (node.textContent?.includes("[1]") && !this.externalCount) {
          node.textContent = excelFormula("=" + node.textContent, (name) => this.resolve(name))
        }
        const type = issue
          ? "e"
          : typeof value === "boolean"
            ? "b"
            : typeof value === "string"
              ? "str"
              : "n"
        cell.setAttribute("t", type)
        const stored =
          one(cell, "v") ?? add(cell, "v", {}, cell.namespaceURI, one(cell, "extLst") ?? null)
        stored.textContent = typeof value === "boolean" ? (value ? "1" : "0") : safeText(format(value))
      }
      if (edits.length) one(root, "dimension")?.setAttribute("ref", "A1:" + letter(width - 1) + height)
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
