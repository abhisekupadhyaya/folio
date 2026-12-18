import { display, type Datum } from "./formula"
import * as fs from "node:fs"
import { dirname, extname, join } from "node:path"
import { randomUUID } from "node:crypto"
import { Csv, writeAll } from "./csv"
import { pack, unpack } from "./xml"
import { Workbook } from "./workbook"
import { DocumentFile } from "./document"
import { Slides } from "./slides"
import { type Model, type Changes, type Patch, type Format, type Slide, type Cell } from "./model"
export { Csv } from "./csv"

function stamp(path: string) {
  const stat = fs.statSync(path, { bigint: true, throwIfNoEntry: false })
  if (stat && !stat.isFile()) throw Error("Only regular files are supported.")
  return stat ? [stat.dev, stat.ino, stat.mtimeNs, stat.size].join(":") : "missing"
}

export class Session {
  private format: Format
  private source: Workbook | Csv | DocumentFile | Slides
  private delta: Changes = new Map()
  private saved: Changes = new Map()
  private revision: string
  private gridEdits = new Map<string, Map<number, string>>()
  constructor(
    readonly path: string,
    backup?: Uint8Array,
    progress?: (n: number) => void
  ) {
    this.format = extname(path).toLowerCase().slice(1) as Format
    this.revision = stamp(path)
    const file = path
    if (!fs.statSync(file).isFile()) throw Error("Only regular files are supported.")
    if (this.format === "csv" || this.format === "tsv") {
      const journal = backup ? JSON.parse(Buffer.from(backup).toString("utf8")) : undefined
      if (journal && journal.revision !== this.revision)
        throw Error(
          "The CSV changed after recovery data was written. Restore the original file before reopening this backup."
        )
      this.source = new Csv(file, this.format === "tsv", progress)
      if (journal) this.edit(journal.patch)
    } else {
      if (fs.statSync(file).size > 64 * 1024 * 1024)
        throw Error("Office archives over 64 MiB are unsupported. Export large spreadsheets as CSV.")
      const parts = unpack(backup ? Buffer.from(backup) : fs.readFileSync(file))
      this.source =
        this.format === "docx"
          ? new DocumentFile(parts)
          : this.format === "pptx"
            ? new Slides(parts)
            : new Workbook(parts)
    }
    if (stamp(path) !== this.revision) {
      this.close()
      throw Error("The file changed while opening. Try again after the other editor finishes writing.")
    }
  }
  close() {
    if (this.source instanceof Csv) this.source.close()
  }
  model(): Model {
    const src = this.source
    if (src instanceof DocumentFile) return src.view(this.delta)
    if (src instanceof Slides)
      return { ...src.model, slides: (this.delta.get("deck") as Slide[]) ?? src.model.slides }
    const grid = src instanceof Csv ? src.model() : src.model
    if (!this.gridEdits.size) return grid
    const sheets = grid.sheets.map((sheet) => ({ ...sheet }))
    for (const [id, values] of this.gridEdits) {
      const [s, r] = id.split(":").map(Number)
      sheets[s].rows = Math.max(sheets[s].rows, r + 1)
      for (const c of values.keys()) sheets[s].cols = Math.max(sheets[s].cols, c + 1)
    }
    return { ...grid, sheets }
  }
  edit(patch: Patch) {
    const inverse: Patch = []
    for (const [id, val] of patch) {
      if (this.source instanceof Csv || this.source instanceof Workbook) {
        const [s, r, c] = id.split(":").map(Number)
        if (
          ![s, r, c].every((n) => Number.isSafeInteger(n) && n >= 0) ||
          s >= (this.source instanceof Csv ? 1 : this.source.model.sheets.length) ||
          c >= 16384 ||
          r >= (this.source instanceof Csv ? this.source.count + 100000 : 1048576) ||
          (typeof val !== "string" && val !== null)
        )
          throw Error("Cell outside supported grid.")
      } else if (this.source instanceof Slides ? id !== "deck" : !/^p:-?\d+$|^order$/.test(id))
        throw Error("Invalid edit.")
    }
    for (const [id, val] of patch) {
      inverse.push([id, this.delta.get(id) ?? null])
      if (val === null) this.delta.delete(id)
      else this.delta.set(id, val)
      if (this.source instanceof Csv || this.source instanceof Workbook) {
        const [s, r, c] = id.split(":").map(Number),
          row = s + ":" + r
        const map = this.gridEdits.get(row) ?? new Map<number, string>()
        if (val === null) map.delete(c)
        else map.set(c, val as string)
        if (map.size) this.gridEdits.set(row, map)
        else this.gridEdits.delete(row)
      }
    }
    return inverse.reverse()
  }
  row(s: number, r: number) {
    const original =
      this.source instanceof Csv
        ? this.source.row(r)
        : this.source instanceof Workbook
          ? this.source.row(s, r)
          : []
    const edits = this.gridEdits.get(s + ":" + r)
    if (!edits) return original
    const row = original.slice()
    for (const [c, text] of edits) row[c] = text
    return row
  }
  range(s: number, rows: number[], c: number, w: number, formatted = false) {
    if (
      !Number.isInteger(c) ||
      c < 0 ||
      !Number.isInteger(w) ||
      w < 1 ||
      c + w > 16384 ||
      rows.length > 5000 ||
      rows.length * w > 100000
    )
      throw Error("Select up to 100,000 cells in 5,000 rows.")
    let length = 0
    const calc = this.source instanceof Workbook ? this.source.calculator(this.delta) : undefined
    const styles = formatted && this.source instanceof Workbook ? this.source.styles[s] : undefined
    return rows.map((r) => {
      if (!Number.isSafeInteger(r) || r < 0) throw Error("Invalid row.")
      const row = this.row(s, r).slice(c, c + w)
      for (const cell of row) length += cell?.length ?? 0
      if (length > 10_000_000) throw Error("Selection contains too much text. Choose a smaller range.")
      if (!calc) return row
      const evaluate = (v: string | undefined, j: number): Datum => (v ? calc.datum(s, r, c + j, v) : v)
      // A blank cell may have a fill even when the row has no values.
      if (styles)
        return Array.from({ length: w }, (_, j) => styles.decorate(r, c + j, evaluate(row[j], j)))
      return row.map(evaluate)
    })
  }
  view(s: number, col: number, term: string, dir: number) {
    const grid = this.model()
    if (grid.kind !== "grid") throw Error("Expected a spreadsheet.")
    const n = grid.sheets[s].rows
    if (n > 100000)
      throw Error(
        "Sort and filter support up to 100,000 rows. Use Find or jump to a cell on larger files."
      )
    const calc = this.source instanceof Workbook ? this.source.calculator(this.delta) : undefined
    const items: { i: number; value: string }[] = []
    let length = 0
    for (let i = 1; i < n; i++) {
      const input = this.row(s, i)[col] ?? ""
      const value = calc ? display(calc.datum(s, i, col, input)) : input
      if (term && !value.toLowerCase().includes(term.toLowerCase())) continue
      if ((length += value.length) > 16000000) throw Error("Column is too large to sort.")
      items.push({ i, value })
    }
    const collator = new Intl.Collator(undefined, { numeric: true, sensitivity: "base" })
    if (dir)
      items.sort(
        (a, b) =>
          dir *
          (a.value && b.value && Number.isFinite(+a.value) && Number.isFinite(+b.value)
            ? +a.value - +b.value
            : collator.compare(a.value, b.value))
      )
    return [0, ...items.map((item) => item.i)]
  }
  async profile(sheet: number, col: number, stop: () => boolean = () => false) {
    const grid = this.model()
    if (grid.kind !== "grid") throw Error("Expected a sheet.")
    const rows = grid.sheets[sheet].rows
    let seen: Set<string> | undefined = new Set()
    let bytes = 0,
      missing = 0,
      numeric = 0,
      sum = 0,
      min = Infinity,
      max = -Infinity,
      duplicates = 0
    const calc = this.source instanceof Workbook ? this.source.calculator(this.delta) : undefined
    for (let r = 1; r < rows; r++) {
      const cell = this.row(sheet, r)[col] ?? ""
      const value = calc ? display(calc.datum(sheet, r, col, cell)) : cell
      if (!value.trim()) missing++
      else {
        if (Number.isFinite(+value)) {
          sum += +value
          numeric++
          min = Math.min(min, +value)
          max = Math.max(max, +value)
        }
        if (seen) {
          if (seen.has(value)) duplicates++
          else if (seen.size >= 100000 || (bytes += value.length) > 4000000) seen = undefined
          else seen.add(value)
        }
      }
      if (r % 2048 === 0) {
        await new Promise<void>((resolve) => setImmediate(resolve))
        if (stop()) return
      }
    }
    return {
      rows: Math.max(0, rows - 1),
      missing,
      numeric,
      duplicates: seen ? duplicates : null,
      sum: numeric ? sum : null,
      average: numeric ? sum / numeric : null,
      min: numeric ? min : null,
      max: numeric ? max : null,
    }
  }
  async find(term: string, { r, c, s }: Cell, stop: () => boolean = () => false) {
    const grid = this.model()
    if (grid.kind !== "grid" || !term) return
    const n = grid.sheets[s].rows,
      query = term.toLowerCase()
    for (let i = 0; i <= n && n; i++) {
      const idx = (r + i) % n,
        row = this.row(s, idx)
      for (let j = i === 0 ? c + 1 : 0; j < row.length; j++)
        if (row[j]?.toLowerCase().includes(query)) return { r: idx, c: j }
      if (i % 4096 === 0) {
        await new Promise<void>((resolve) => setImmediate(resolve))
        if (stop()) return
      }
    }
  }
  // VS Code may back up after every pause in typing. Journal only the difference
  // from the most recent on-disk CSV, including edits undone since a save.
  backup() {
    if (!(this.source instanceof Csv)) return pack(this.source.save(this.delta))
    const patch: Patch = []
    for (const [id, value] of this.delta) if (value !== this.saved.get(id)) patch.push([id, value])
    for (const id of this.saved.keys())
      if (!this.delta.has(id)) {
        const [, r, c] = id.split(":").map(Number)
        patch.push([id, this.source.row(r)[c] ?? ""])
      }
    return Buffer.from(JSON.stringify({ revision: this.revision, patch }))
  }
  download(dest: string) {
    const source = fs.statSync(this.path, { bigint: true, throwIfNoEntry: false })
    const target = fs.statSync(dest, { bigint: true, throwIfNoEntry: false })
    if (
      dest === this.path ||
      (source && target && source.dev === target.dev && source.ino === target.ino)
    )
      throw Error("Choose a different filename for the download.")
    this.save(dest)
  }
  save(dest = this.path) {
    const original = dest === this.path
    if (extname(dest).toLowerCase() !== "." + this.format)
      throw Error("Save a copy with the same file extension.")
    const stat = fs.lstatSync(dest, { throwIfNoEntry: false })
    if (stat && !stat.isFile()) throw Error("Cannot replace a link or special file. Use Save As.")
    const expected = original ? this.revision : stamp(dest)
    const check = () => {
      if (expected !== stamp(dest))
        throw Error("The file changed on disk. Use Save As to protect both versions.")
    }
    check()
    const temp = join(dirname(dest), ".folio-" + randomUUID() + ".tmp")
    let fd = fs.openSync(temp, "wx", 0o600)
    try {
      if (this.source instanceof Csv) this.source.save(fd, this.delta)
      else writeAll(fd, pack(this.source.save(this.delta)))
      if (stat) fs.fchmodSync(fd, stat.mode & 0o777)
      fs.fsyncSync(fd)
      fs.closeSync(fd)
      fd = -1
      check()
      fs.renameSync(temp, dest)
      if (original) {
        this.revision = stamp(dest)
        this.saved = new Map(this.delta)
      }
    } finally {
      if (fd !== -1) fs.closeSync(fd)
      fs.rmSync(temp, { force: true })
    }
  }
}
