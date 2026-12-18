import { address, letter, type CellStyle } from "./model"

export type Datum =
  | string
  | { raw: string; display: string; note?: string; error?: boolean; style?: CellStyle }
  | null
  | undefined
export const raw = (v: Datum) => (typeof v === "object" ? v?.raw : v) ?? ""
export const display = (v: Datum) => (typeof v === "object" ? v?.display : v) ?? ""

export const functions = [
  "SUM",
  "AVERAGE",
  "COUNT",
  "MIN",
  "MAX",
  "COUNTA",
  "COUNTBLANK",
  "SUMIF",
  "SUMIFS",
  "COUNTIF",
  "COUNTIFS",
  "AVERAGEIF",
  "IF",
  "IFERROR",
  "AND",
  "OR",
  "NOT",
  "TRUE",
  "FALSE",
  "ISBLANK",
  "ISNUMBER",
  "ISTEXT",
  "ROUND",
  "ROUNDUP",
  "ROUNDDOWN",
  "INT",
  "ABS",
  "MOD",
  "POWER",
  "SQRT",
  "PRODUCT",
  "CONCATENATE",
  "LEFT",
  "RIGHT",
  "LEN",
  "TRIM",
  "UPPER",
  "LOWER",
]
export class FormulaIssue extends Error {
  constructor(
    readonly code: string,
    message: string,
    readonly cacheable = false
  ) {
    super(message)
  }
}
export type Scalar = string | number | boolean | null
export type Point = { r: number; c: number }
export type Ref = { kind: "ref"; sheet?: string; start: Point; end?: Point; whole: boolean }
export type Expr =
  | { kind: "value"; value: Scalar }
  | Ref
  | { kind: "op"; op: string; args: Expr[] }
  | { kind: "call"; name: string; args: Expr[] }

// Quoted sheet names and string literals are indivisible, including escaped quotes.
// Parsing never reads a worksheet, so validating a large reference has constant cost.
const tokenPattern =
  /"(?:[^"]|"")*"|'(?:[^']|'')*'|[A-Za-z_\\\u0080-\uffff$][A-Za-z0-9_.$\\\u0080-\uffff]*|(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?|<>|>=|<=|[^\s]/gu
function tokens(formula: string) {
  if (formula.length > 8193) throw new FormulaIssue("#ERROR!", "Formula exceeds 8,192 characters.")
  return formula.slice(1).match(tokenPattern) ?? []
}
const isQuoted = (t: string) => t.startsWith('"') || t.startsWith("'")
function functionName(t: string) {
  return t.toUpperCase().replace(/^_XLFN\./, "")
}
const precedence: Record<string, number> = {
  "=": 1,
  "<>": 1,
  "<": 1,
  ">": 1,
  "<=": 1,
  ">=": 1,
  "&": 2,
  "+": 3,
  "-": 3,
  "*": 4,
  "/": 4,
  "^": 5,
}
function invalid(message: string): never {
  throw new FormulaIssue("#ERROR!", message)
}

export function parseFormula(formula: string) {
  const parts = tokens(formula)
  let i = 0,
    depth = 0
  function take(t: string) {
    if (parts[i] !== t) return false
    i++
    return true
  }
  function close() {
    if (!take(")")) invalid("Expected a closing parenthesis.")
  }
  function point(t: string, whole: boolean) {
    const name = t.replace(/\$/g, "")
    const ref = address(whole ? name + "1" : name)
    if (!ref || ref.c >= 16384 || ref.r >= 1048576)
      throw new FormulaIssue("#REF!", "Invalid cell reference " + t + ".")
    return ref
  }
  function atom(): Expr {
    if (take("(")) {
      const node = expression()
      close()
      return node
    }
    if (take("-") || take("+")) return { kind: "op", op: parts[i - 1], args: [expression(6)] }
    let t = parts[i++]
    if (!t) invalid("Expected a value or cell reference.")
    if (t.startsWith('"') && t.length >= 2)
      return { kind: "value", value: t.slice(1, -1).replaceAll('""', '"') }
    if (/^[\d.]/.test(t) && Number.isFinite(+t)) return { kind: "value", value: +t }
    if (take("(")) {
      const name = functionName(t)
      if (!functions.includes(name))
        throw new FormulaIssue("#NAME?", "Unsupported formula function " + name + ".")
      const args: Expr[] = []
      if (!take(")")) {
        do {
          args.push([",", ";", ")"].includes(parts[i]) ? { kind: "value", value: null } : expression())
          if (args.length > 255) invalid("Too many function arguments.")
        } while (take(",") || take(";"))
        close()
      }
      return { kind: "call", name, args }
    }
    let sheet: string | undefined
    if (take("!")) {
      sheet = t.startsWith("'") ? t.slice(1, -1).replaceAll("''", "'") : t
      if (!sheet || /[\[\]:\\/?*]/.test(sheet.replace(/^\[\d+\]/, "")))
        invalid("Use a sheet in this workbook.")
      t = parts[i++] ?? ""
    } else if (/^(true|false)$/i.test(t)) return { kind: "value", value: t.toUpperCase() === "TRUE" }
    const whole = /^\$?[A-Za-z]+$/.test(t)
    if (!/^\$?[A-Za-z]+(?:\$?[1-9]\d*)?$/.test(t) || (whole && parts[i] !== ":"))
      invalid("Expected a cell reference, found " + t + ".")
    const start = point(t, whole)
    if (!take(":")) return { kind: "ref", sheet, start, whole }
    const last = parts[i++] ?? ""
    if (!(whole ? /^\$?[A-Za-z]+$/ : /^\$?[A-Za-z]+\$?[1-9]\d*$/).test(last))
      invalid("Finish the range with a matching reference.")
    const end = point(last, whole)
    return {
      kind: "ref",
      sheet,
      whole,
      start: { r: Math.min(start.r, end.r), c: Math.min(start.c, end.c) },
      end: { r: Math.max(start.r, end.r), c: Math.max(start.c, end.c) },
    }
  }
  function expression(min = 1): Expr {
    if (++depth > 96) invalid("Formula is nested too deeply.")
    let left = atom()
    while (take("%")) left = { kind: "op", op: "%", args: [left] }
    while (Object.hasOwn(precedence, parts[i]) && precedence[parts[i]] >= min) {
      const op = parts[i++]
      left = { kind: "op", op, args: [left, expression(precedence[op] + 1)] }
    }
    depth--
    return left
  }
  const tree = expression()
  if (i !== parts.length) invalid("Unexpected token " + parts[i] + ".")
  return tree
}

// Excel stores invariant function names and comma separators in OOXML.
export function excelFormula(formula: string, resolve: (sheet: string) => string) {
  parseFormula(formula)
  const parts = tokens(formula)
  return parts
    .map((t, i) => {
      if (t === ";") return ","
      if (parts[i + 1] === "!") {
        const name = t.startsWith("'") ? t.slice(1, -1).replaceAll("''", "'") : t
        const resolved = resolve(name)
        if (resolved !== name) return "'" + resolved.replaceAll("'", "''") + "'"
      }
      if (parts[i + 1] === "(" && /^[a-z_]/i.test(t)) {
        const name = functionName(t)
        return name
      }
      return t
    })
    .join("")
}

// Followers of a shared Excel formula inherit relative addresses from its master.
export function translateFormula(formula: string, dr: number, dc: number) {
  const parts = tokens(formula)
  return (
    "=" +
    parts
      .map((t, i) => {
        if (isQuoted(t) || parts[i + 1] === "!" || parts[i + 1] === "(") return t
        const m = /^(\$?)([a-z]+)(\$?)([1-9]\d*)?$/i.exec(t)
        if (!m || (!m[4] && parts[i + 1] !== ":" && parts[i - 1] !== ":")) return t
        const cell = address(m[2] + (m[4] ?? "1"))!
        const r = cell.r + (m[3] || !m[4] ? 0 : dr),
          c = cell.c + (m[1] ? 0 : dc)
        if (r < 0 || c < 0 || r >= 1048576 || c >= 16384) return "#REF!"
        return m[1] + letter(c) + m[3] + (m[4] ? String(r + 1) : "")
      })
      .join("")
  )
}
