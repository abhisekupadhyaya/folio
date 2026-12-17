import { openSync, readSync, closeSync, fstatSync, writeSync } from "node:fs"
import { isUtf8 } from "node:buffer"
import type { Changes, Grid } from "./model"

const MB = 1024 * 1024
const MAX_RECORD = 8 * MB
const MAX_COLS = 16384
const MAX_BLOCK = 128
type Block = { offset: number; row: number }
type RecordLine = { start: number; end: number; raw: string; cells?: string[] }

export function writeAll(fd: number, bytes: Buffer) {
  let pos = 0
  while (pos < bytes.length) pos += writeSync(fd, bytes, pos, bytes.length - pos)
}
function detect(sample: Buffer) {
  const counts = new Map([
    [44, 0],
    [59, 0],
    [9, 0],
    [124, 0],
  ])
  let quote = false
  for (const b of sample) {
    if (b === 34) quote = !quote
    if (quote) continue
    if (b === 10 || b === 13) break
    if (counts.has(b)) counts.set(b, counts.get(b)! + 1)
  }
  return String.fromCharCode([...counts].sort((a, b) => b[1] - a[1])[0][0])
}
function split(raw: string, delimiter: string) {
  if (!raw.includes('"')) return raw.split(delimiter)
  const parts: string[] = []
  let quote = false,
    begin = 0
  for (let i = 0; i < raw.length; i++) {
    if (raw[i] === '"') quote = !quote
    if (!quote && raw[i] === delimiter) {
      parts.push(raw.slice(begin, i))
      begin = i + 1
    }
  }
  parts.push(raw.slice(begin))
  return parts
}
const decode = (part: string) => (part.startsWith('"') ? part.slice(1, -1).replace(/""/g, '"') : part)

// A read-only file handle remains pinned to the original inode across atomic saves.
// Offsets are bytes, never UTF-16 positions. Each block spans at most 128 records.
export class Csv {
  readonly fd: number
  readonly size: number
  readonly blocks: Block[] = []
  delimiter = ","
  eol = "\n"
  count = 0
  cols = 1
  private bom = 0
  private finalBreak = false
  private cache = new Map<number, RecordLine[]>()
  private cacheBytes = 0

  constructor(path: string, tsv = false, progress?: (n: number) => void) {
    this.fd = openSync(path, "r")
    try {
      this.size = fstatSync(this.fd).size
      const head = this.read(0, Math.min(this.size, 65536))
      if (head.subarray(0, 3).equals(Buffer.from([239, 187, 191]))) this.bom = 3
      this.delimiter = tsv ? "\t" : detect(head)
      this.index(progress)
    } catch (e) {
      this.close()
      throw e
    }
  }
  close() {
    closeSync(this.fd)
  }
  model(): Grid {
    return {
      kind: "grid",
      delimiter: this.delimiter,
      sheets: [{ name: "Data", rows: this.count, cols: this.cols }],
    }
  }
  private read(start: number, end: number) {
    const data = Buffer.allocUnsafe(end - start)
    for (let n = 0; n < data.length;) {
      const got = readSync(this.fd, data, n, data.length - n, start + n)
      if (!got) throw Error("File changed during reading. Reopen it to continue.")
      n += got
    }
    return data
  }
  private index(progress?: (n: number) => void) {
    const sep = this.delimiter.charCodeAt(0),
      decoder = new TextDecoder("utf-8", { fatal: true })
    let quoted = false,
      afterQuote = false,
      field = true,
      cr = false,
      start = this.bom,
      columns = 1,
      last = 0
    this.blocks.push({ row: 0, offset: start })
    const end = (at: number) => {
      if (at - start > MAX_RECORD || columns > MAX_COLS)
        throw Error("CSV record exceeds 8 MiB or 16,384 fields at row " + (this.count + 1))
      this.cols = Math.max(this.cols, columns)
      this.count++
      const prev = this.blocks[this.blocks.length - 1]
      if (this.count - prev.row >= MAX_BLOCK || at - prev.offset >= MB)
        this.blocks.push({ row: this.count, offset: at })
      columns = 1
      field = true
      afterQuote = false
      start = at
    }
    for (let pos = start; pos < this.size; pos += 2 * MB) {
      const chunk = this.read(pos, Math.min(pos + 2 * MB, this.size))
      try {
        decoder.decode(chunk, { stream: true })
      } catch {
        throw Error("Convert the file to UTF-8 before editing.")
      }
      if (chunk.includes(0))
        throw Error("This file contains binary data. Open a UTF-8 CSV or TSV instead.")
      for (let i = 0; i < chunk.length; i++) {
        const b = chunk[i]
        if (cr) {
          cr = false
          if (!this.count) this.eol = b === 10 ? "\r\n" : "\r"
          if (b === 10) {
            end(pos + i + 1)
            continue
          }
          end(pos + i)
        }
        if (b === 34) {
          if (quoted) {
            quoted = false
            afterQuote = true
          } else if (field || afterQuote) {
            quoted = true
            afterQuote = false
            field = false
          } else throw Error("Unexpected quote in CSV row " + (this.count + 1))
          continue
        }
        if (quoted) continue
        if (b === 13) {
          cr = true
          continue
        }
        if (b === 10) {
          end(pos + i + 1)
          continue
        }
        if (afterQuote && b !== sep)
          throw Error("Unexpected character after closing quote in row " + (this.count + 1))
        field = b === sep
        afterQuote = false
        if (field) columns++
      }
      if (Date.now() - last > 120) {
        progress?.((pos + chunk.length) / this.size)
        last = Date.now()
      }
    }
    decoder.decode()
    if (quoted) throw Error("Unclosed quoted field on row " + (this.count + 1))
    if (cr) {
      if (!this.count) this.eol = "\r"
      end(this.size)
    }
    this.finalBreak = start === this.size && this.count > 0
    if (start < this.size) end(this.size)
    if (this.blocks.at(-1)!.offset !== this.size)
      this.blocks.push({ row: this.count, offset: this.size })
  }
  private line(row: number) {
    let lo = 0,
      hi = this.blocks.length - 1
    while (lo + 1 < hi) {
      const mid = Math.floor((lo + hi) / 2)
      if (this.blocks[mid].row <= row) lo = mid
      else hi = mid
    }
    const { row: first, offset } = this.blocks[lo]
    let rows = this.cache.get(lo)
    if (!rows) {
      const bytes = this.read(offset, this.blocks[hi].offset)
      if (this.cacheBytes + bytes.length > 8 * MB || this.cache.size >= 16) {
        this.cache.clear()
        this.cacheBytes = 0
      }
      rows = []
      let begin = 0,
        quoted = false
      for (let i = 0; i <= bytes.length; i++) {
        const b = bytes[i]
        if (b === 34) quoted = !quoted
        if (!quoted && (b === 13 || b === 10 || i === bytes.length)) {
          if (begin < bytes.length)
            rows.push({ start: offset + begin, end: offset + i, raw: bytes.toString("utf8", begin, i) })
          if (b === 13 && bytes[i + 1] === 10) i++
          begin = i + 1
        }
      }
      this.cache.set(lo, rows)
      this.cacheBytes += bytes.length
    }
    return rows[row - first]
  }
  row(row: number) {
    if (row < 0 || row >= this.count) return []
    const item = this.line(row)
    return (item.cells ??= split(item.raw, this.delimiter).map(decode))
  }
  private encode(text: string) {
    return /["\r\n]/.test(text) || text.includes(this.delimiter) || /^\s|\s$/.test(text)
      ? '"' + text.replace(/"/g, '""') + '"'
      : text
  }
  save(fd: number, changes: Changes) {
    const edits = new Map<number, Map<number, string>>()
    for (const [key, value] of changes) {
      const [, r, c] = key.split(":").map(Number)
      if (!edits.has(r)) edits.set(r, new Map())
      edits.get(r)!.set(c, String(value))
    }
    let cursor = 0,
      next = this.count
    const copy = (to: number) => {
      while (cursor < to) {
        const stop = Math.min(to, cursor + 2 * MB)
        writeAll(fd, this.read(cursor, stop))
        cursor = stop
      }
    }
    for (const r of [...edits.keys()].sort((a, b) => a - b)) {
      const old = r < this.count ? this.line(r) : undefined
      const fields = old ? split(old.raw, this.delimiter) : []
      for (const [c, text] of edits.get(r)!) {
        if (text.includes("\0")) throw Error("CSV values cannot contain null bytes.")
        fields[c] = this.encode(text)
      }
      const data = Buffer.from(fields.join(this.delimiter))
      if (data.length + 2 > MAX_RECORD || !isUtf8(data))
        throw Error("Edited record exceeds the CSV size limit.")
      if (old) {
        copy(old.start)
        cursor = old.end
      } else {
        copy(this.size)
        if (next === this.count && this.count && !this.finalBreak) writeAll(fd, Buffer.from(this.eol))
        while (next < r) {
          const n = Math.min(8192, r - next)
          writeAll(fd, Buffer.from(this.eol.repeat(n)))
          next += n
        }
        next++
      }
      writeAll(fd, data)
      if (!old) writeAll(fd, Buffer.from(this.eol))
    }
    copy(this.size)
  }
}
