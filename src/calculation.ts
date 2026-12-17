import { FormulaIssue, parseFormula, type Expr, type Ref, type Scalar, type Datum } from "./formula"
import { key, type Sheet } from "./model"

type Range = { height: number; width: number; get: (i: number) => Scalar }
type Value = Scalar | Range
const isRange = (v: Value): v is Range => v !== null && typeof v === "object"
const blank = (v: Scalar) => v === null || v === ""
const numeric = /^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i
const bad = (message: string, code = "#VALUE!"): never => {
  throw new FormulaIssue(code, message, true)
}
function scalar(v: Value): Scalar {
  if (!isRange(v)) return v
  if (v.height * v.width === 1) return v.get(0)
  return bad("Expected a single value.")
}
function number(v: Value) {
  const n = Number(scalar(v))
  if (!Number.isFinite(n)) return bad("Expected a number.")
  return n
}
function finite(v: number) {
  if (!Number.isFinite(v)) return bad("Invalid numeric result.", "#NUM!")
  return v
}
export function format(v: Scalar) {
  if (typeof v === "boolean") return v ? "TRUE" : "FALSE"
  if (typeof v === "number") return String(+v.toPrecision(15))
  return v ?? ""
}
function compare(a: Scalar, b: Scalar) {
  if (a === b) return 0
  if (a === null) a = typeof b === "number" ? 0 : ""
  if (b === null) b = typeof a === "number" ? 0 : ""
  if (typeof a === "number" && typeof b === "number") return a - b
  const x = format(a).toUpperCase(),
    y = format(b).toUpperCase()
  return x === y ? 0 : x > y ? 1 : -1
}
function test(order: number, op: string) {
  switch (op) {
    case "<>":
      return order !== 0
    case ">":
      return order > 0
    case ">=":
      return order >= 0
    case "<":
      return order < 0
    case "<=":
      return order <= 0
    default:
      return order === 0
  }
}
// Match Excel's * and ? wildcards without treating a cell as a regular expression.
function wildcard(pattern: string) {
  const parts = pattern.toUpperCase().match(/~[~?*]|[\s\S]/gu) ?? []
  return (input: string) => {
    const chars = [...input.toUpperCase()]
    let i = 0,
      j = 0,
      star = -1,
      retry = 0
    while (i < chars.length) {
      if (parts[j] === "*") {
        star = j++
        retry = i
      } else if (parts[j] === "?" || parts[j]?.at(-1) === chars[i]) {
        i++
        j++
      } else if (star >= 0) {
        i = ++retry
        j = star + 1
      } else return false
    }
    while (parts[j] === "*") j++
    return j === parts.length
  }
}
function criterion(q: Scalar) {
  const source = format(q ?? 0)
  const prefix = /^(<>|<=|>=|=|<|>)/.exec(source)?.[0] ?? ""
  const target = source.slice(prefix.length),
    op = prefix || "="
  if (target === "") return (v: Scalar) => (op === "<>" ? !blank(v) : blank(v))
  if (numeric.test(target)) {
    return (v: Scalar) => {
      if (blank(v)) return false
      if (typeof v === "string" && !numeric.test(v)) return op === "<>"
      return test(Number(v) - Number(target), op)
    }
  }
  if (/[?*~]/.test(target) && (op === "=" || op === "<>")) {
    if (target.length > 255) bad("Wildcard criteria are limited to 255 characters.")
    const matches = wildcard(target)
    return (v: Scalar) => (typeof v === "string" && matches(v)) === (op === "=")
  }
  return (v: Scalar) => !blank(v) && test(compare(v, target), op)
}
function asRange(v: Value): Range {
  return isRange(v) ? v : { height: 1, width: 1, get: () => v }
}
function conditional(name: string, args: Value[]) {
  const plural = name.endsWith("IFS"),
    count = name.startsWith("COUNT")
  const pairs = plural ? args.slice(count ? 0 : 1) : args.slice(0, 2)
  if (!pairs.length || pairs.length % 2 || (!plural && args.length > (count ? 2 : 3)))
    return bad("Expected a range and a criterion for each condition.")
  const result = asRange(count ? pairs[0] : plural ? args[0] : (args[2] ?? args[0]))
  const checks = []
  for (let i = 0; i < pairs.length; i += 2) {
    const range = asRange(pairs[i])
    if (result.width !== range.width || result.height !== range.height)
      return bad("Condition ranges must have the same dimensions.")
    checks.push({ range, matches: criterion(scalar(pairs[i + 1])) })
  }
  let hits = 0,
    total = 0
  for (let i = 0; i < result.height * result.width; i++) {
    if (!checks.every((c) => c.matches(c.range.get(i)))) continue
    if (count) {
      hits++
      continue
    }
    const v = result.get(i)
    if (typeof v === "number") {
      hits++
      total += v
    }
  }
  if (count) return hits
  if (name === "AVERAGEIF") return hits ? total / hits : bad("No numeric matches.", "#DIV/0!")
  return total
}
function aggregate(name: string, args: Value[]): Scalar {
  let count = 0,
    nonempty = 0,
    empty = 0,
    total = 0,
    product = 1,
    min = Infinity,
    max = -Infinity,
    text = ""
  for (const arg of args) {
    const range = asRange(arg)
    for (let i = 0; i < range.height * range.width; i++) {
      const value = range.get(i)
      if (name === "CONCATENATE") {
        text += format(value)
        if (text.length > 32767) bad("Result text is too long.")
      }
      if (blank(value)) empty++
      if (value !== null) nonempty++
      if (typeof value !== "number") continue
      total += value
      product *= value
      count++
      min = Math.min(min, value)
      max = Math.max(max, value)
    }
  }
  switch (name) {
    case "SUM":
      return total
    case "PRODUCT":
      return count ? product : 0
    case "MIN":
      return count ? min : 0
    case "MAX":
      return count ? max : 0
    case "COUNT":
      return count
    case "COUNTA":
      return nonempty
    case "COUNTBLANK":
      return empty
    case "CONCATENATE":
      return text
    default:
      return count ? total / count : bad("No numeric values to average.", "#DIV/0!")
  }
}
function call(name: string, args: Value[]): Scalar {
  if (["COUNTIF", "COUNTIFS", "SUMIF", "SUMIFS", "AVERAGEIF"].includes(name))
    return conditional(name, args)
  if (
    ["SUM", "PRODUCT", "MIN", "MAX", "COUNT", "COUNTA", "COUNTBLANK", "AVERAGE", "CONCATENATE"].includes(
      name
    )
  )
    return aggregate(name, args)
  if (name === "TRUE" || name === "FALSE") return name === "TRUE"
  if (args.length === 0) bad("Expected a function argument.")
  const first = scalar(args[0]),
    str = format(first)
  switch (name) {
    case "AND":
      return args.every((v) => !!scalar(v))
    case "OR":
      return args.some((v) => !!scalar(v))
    case "NOT":
      return !first
    case "ISNUMBER":
      return typeof first === "number"
    case "ISTEXT":
      return typeof first === "string"
    case "ISBLANK":
      return first === null
    case "LEN":
      return str.length
    case "TRIM":
      return str.trim().replace(/ +/g, " ")
    case "UPPER":
      return str.toUpperCase()
    case "LOWER":
      return str.toLowerCase()
    case "LEFT":
    case "RIGHT": {
      const n = Math.trunc(number(args[1] ?? 1))
      if (n < 0) return bad("Negative text length.")
      return name === "LEFT" ? str.slice(0, n) : str.slice(Math.max(0, str.length - n))
    }
    case "ABS":
      return Math.abs(number(first))
    case "INT":
      return Math.floor(number(first))
    case "SQRT":
      return Math.sqrt(number(first))
    case "POWER":
      return number(first) ** number(args[1])
    case "MOD": {
      const n = number(first),
        by = number(args[1])
      return by ? n - by * Math.floor(n / by) : bad("Division by zero.", "#DIV/0!")
    }
    case "ROUND":
    case "ROUNDUP":
    case "ROUNDDOWN": {
      const n = number(first),
        factor = 10 ** Math.trunc(number(args[1] ?? 0))
      const x = +(Math.abs(n) * factor).toPrecision(15)
      const round = name === "ROUND" ? Math.round : name === "ROUNDUP" ? Math.ceil : Math.floor
      return (Math.sign(n) * round(x)) / factor
    }
    default:
      throw new FormulaIssue("#NAME?", "Unsupported function " + name + ".")
  }
}
function operator(op: string, args: Scalar[]): Scalar {
  const [x, y] = args
  if (op === "&") return format(x) + format(y)
  if (op === "%") return number(x) / 100
  if (args.length === 1) return op === "-" ? -number(x) : number(x)
  switch (op) {
    case "+":
      return number(x) + number(y)
    case "-":
      return number(x) - number(y)
    case "*":
      return number(x) * number(y)
    case "/":
      return number(y) === 0 ? bad("Division by zero.", "#DIV/0!") : number(x) / number(y)
    case "^":
      return number(x) ** number(y)
    default:
      return test(compare(x, y), op)
  }
}

export type FormulaBook = {
  sheets: Sheet[]
  sheetIndex: (name: string) => number
  read: (s: number, r: number, c: number) => string
  type: (s: number, r: number, c: number) => string
  stored: (s: number, r: number, c: number) => string | undefined
}
export type Result = { value: Scalar; issue?: FormulaIssue }

// One memo per read batch. Rebuilding after edits also invalidates cross-sheet dependencies.
export class Calculator {
  private memo = new Map<string, Result>()
  private visiting = new Set<string>()
  constructor(
    private book: FormulaBook,
    private remaining = 2_000_000
  ) {}
  private read(s: number, r: number, c: number): Scalar {
    if (--this.remaining < 0)
      throw new FormulaIssue("#LIMIT!", "Calculation limit reached. Try a smaller range.")
    const raw = this.book.read(s, r, c)
    if (raw.startsWith("=")) {
      const result = this.result(s, r, c, raw)
      if (result.issue) throw result.issue
      return result.value
    }
    if (raw === "") return null
    if (raw.startsWith("'")) return raw.slice(1)
    const type = this.book.type(s, r, c)
    if (type === "b") return raw === "TRUE"
    if (type === "e") return bad("Referenced cell has an error.", raw)
    if (["s", "str", "inlineStr"].includes(type)) return raw
    return numeric.test(raw) && Number.isFinite(+raw) ? +raw : raw
  }
  private reference(ref: Ref, current: number): Value {
    const s = ref.sheet === undefined ? current : this.book.sheetIndex(ref.sheet)
    if (s < 0)
      throw new FormulaIssue(
        "#REF!",
        "Cannot resolve sheet " + ref.sheet + ". Use a sheet name in this workbook."
      )
    const { r, c } = ref.start
    if (!ref.end) return this.read(s, r, c)
    const width = ref.end.c - c + 1
    const height = ref.whole ? this.book.sheets[s].rows : ref.end.r - r + 1
    return {
      width,
      height,
      get: (i: number) => this.read(s, r + Math.floor(i / width), c + (i % width)),
    }
  }
  private evaluate(expr: Expr, s: number): Value {
    if (expr.kind === "value") return expr.value
    if (expr.kind === "ref") return this.reference(expr, s)
    if (expr.kind === "op")
      return operator(
        expr.op,
        expr.args.map((a) => scalar(this.evaluate(a, s)))
      )
    const { name, args } = expr
    if (name === "IF") {
      if (args.length < 2 || args.length > 3) bad("IF expects two or three arguments.")
      const branch = scalar(this.evaluate(args[0], s)) ? args[1] : args[2]
      return branch ? this.evaluate(branch, s) : false
    }
    if (name === "IFERROR") {
      if (args.length !== 2) bad("IFERROR expects two arguments.")
      try {
        return this.evaluate(args[0], s)
      } catch (e) {
        if (!(e instanceof FormulaIssue && e.cacheable)) throw e
        return this.evaluate(args[1], s)
      }
    }
    const v = call(
      name,
      args.map((a) => this.evaluate(a, s))
    )
    return typeof v === "number" ? finite(v) : v
  }
  result(s: number, r: number, c: number, raw: string): Result {
    const id = key(s, r, c),
      prev = this.memo.get(id)
    if (prev) return prev
    if (this.visiting.has(id)) throw new FormulaIssue("#CYCLE!", "Circular formula reference.")
    if (this.visiting.size > 128) throw new FormulaIssue("#LIMIT!", "Formula chain is too deep.")
    this.visiting.add(id)
    let out: Result
    try {
      const value = scalar(this.evaluate(parseFormula(raw), s)) ?? 0
      if (typeof value === "string" && value.length > 32767) bad("Result text is too long.")
      out = { value: typeof value === "number" ? finite(value) : value }
    } catch (error) {
      const issue =
        error instanceof FormulaIssue
          ? error
          : new FormulaIssue("#ERROR!", "Unable to evaluate this formula.")
      out = { value: issue.code, issue }
    } finally {
      this.visiting.delete(id)
    }
    this.memo.set(id, out)
    return out
  }
  datum(s: number, r: number, c: number, raw: string): Datum {
    if (!raw.startsWith("=")) return raw.startsWith("'") ? { raw, display: raw.slice(1) } : raw
    const { value, issue } = this.result(s, r, c, raw)
    if (!issue) return { raw, display: format(value) }
    const cached = issue.cacheable ? undefined : this.book.stored(s, r, c)
    if (cached !== undefined) return { raw, display: cached, note: "Last saved value. " + issue.message }
    return { raw, display: issue.code, note: issue.message, error: true }
  }
}
