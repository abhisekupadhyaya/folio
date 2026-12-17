import { address } from "./model"

export type Datum = string | { raw: string; display: string } | null | undefined
export const raw = (v: Datum) => (typeof v === "object" ? v?.raw : v) ?? ""
export const display = (v: Datum) => (typeof v === "object" ? v?.display : v) ?? ""

// Small arithmetic grammar. Unsupported formulas remain visible as expressions.
export function calculate(
  formula: string,
  read: (r: number, c: number) => string,
  budget = { left: 20000 },
  depth = 0,
  syntaxOnly = false
): string {
  try {
    if (formula.length > 2048 || depth > 20) throw Error()
    const expr = formula.slice(1).toUpperCase().replace(/[\s$]/g, "")
    const tokens = expr.match(/[A-Z]+\d*|(?:\d*\.)?\d+|[()+*/,:-]/g) ?? []
    if (tokens.join("") !== expr) throw Error()
    let i = 0
    function take(t: string) {
      if (tokens[i] === t) {
        i++
        return true
      }
      return false
    }
    function value(r: number, c: number) {
      if (--budget.left < 0 || r > 1048575 || c > 16383) throw Error()
      if (syntaxOnly) return "1"
      const str = read(r, c)
      return str.startsWith("=") ? calculate(str, read, budget, depth + 1) : str
    }
    function atom(): number {
      if (take("-")) return -atom()
      if (take("(")) {
        const n = sum()
        if (!take(")")) throw Error()
        return n
      }
      const t = tokens[i++]
      if (!t) throw Error()
      const ref = address(t)
      if (ref) return Number(value(ref.r, ref.c))
      if (take("(")) {
        const numbers: number[] = []
        do {
          const first = address(tokens[i] ?? ""),
            last = address(tokens[i + 2] ?? "")
          if (first && tokens[i + 1] === ":" && last) {
            i += 3
            if (first.r > last.r || first.c > last.c) throw Error()
            for (let r = first.r; r <= last.r; r++)
              for (let c = first.c; c <= last.c; c++) {
                const v = value(r, c)
                if (v.startsWith("=")) throw Error()
                if (v.trim() && Number.isFinite(+v)) numbers.push(+v)
              }
          } else numbers.push(sum())
        } while (take(","))
        if (!take(")")) throw Error()
        const total = numbers.reduce((a, b) => a + b, 0)
        switch (t) {
          case "SUM":
            return total
          case "COUNT":
            return numbers.length
          case "AVERAGE":
            return total / numbers.length
          case "MAX":
            return Math.max(...numbers)
          case "MIN":
            return Math.min(...numbers)
          default:
            throw Error()
        }
      }
      if (!/^(?:\d*\.)?\d+$/.test(t)) throw Error()
      return Number(t)
    }
    function product() {
      let n = atom()
      while (true) {
        if (take("*")) n *= atom()
        else if (take("/")) n /= atom()
        else return n
      }
    }
    function sum() {
      let n = product()
      while (true) {
        if (take("+")) n += product()
        else if (take("-")) n -= product()
        else return n
      }
    }
    const result = sum()
    if (i !== tokens.length) throw Error()
    if (syntaxOnly) return "ok"
    if (!Number.isFinite(result)) throw Error()
    return String(+result.toPrecision(14))
  } catch {
    return formula
  }
}
