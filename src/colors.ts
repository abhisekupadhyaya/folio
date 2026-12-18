import { attr, children, one, type El } from "./xml"

// Spreadsheet theme indices do not follow the physical order of the XML elements.
export const slots = [
  "lt1",
  "dk1",
  "lt2",
  "dk2",
  "accent1",
  "accent2",
  "accent3",
  "accent4",
  "accent5",
  "accent6",
  "hlink",
  "folHlink",
]
const defaults = [
  "FFFFFF",
  "000000",
  "EEECE1",
  "1F497D",
  "4F81BD",
  "C0504D",
  "9BBB59",
  "8064A2",
  "4BACC6",
  "F79646",
  "0000FF",
  "800080",
]
export type Palette = Map<string, string>
type Triple = [number, number, number]
const clamp = (n: number) => Math.min(1, Math.max(0, n))
const byte = (n: number) =>
  Math.round(clamp(n) * 255)
    .toString(16)
    .padStart(2, "0")
    .toUpperCase()
const hex = (rgb: Triple, alpha = 1) => "#" + rgb.map(byte).join("") + (alpha < 1 ? byte(alpha) : "")
const channels = (color: string) =>
  [1, 3, 5].map((i) => parseInt(color.slice(i, i + 2), 16) / 255) as Triple
export const rgb = (v: string) => (/^[\da-f]{6}$/i.test(v) ? "#" + v.toUpperCase() : undefined)
export function percent(value: string) {
  const n = value.endsWith("%") ? Number(value.slice(0, -1)) / 100 : Number(value) / 100000
  return Number.isFinite(n) ? n : 0
}

function hsl([r, g, b]: Triple): Triple {
  const max = Math.max(r, g, b),
    min = Math.min(r, g, b),
    delta = max - min,
    l = (max + min) / 2
  if (!delta) return [0, 0, l]
  const h = max === r ? (g - b) / delta : max === g ? 2 + (b - r) / delta : 4 + (r - g) / delta
  return [((h + 6) % 6) / 6, delta / (1 - Math.abs(2 * l - 1)), l]
}
function toRgb([h, s, l]: Triple): Triple {
  const a = clamp(s) * Math.min(clamp(l), 1 - clamp(l))
  return [0, 8, 4].map((n) => {
    const k = (n + (((h % 1) + 1) % 1) * 12) % 12
    return clamp(l) - a * Math.max(-1, Math.min(k - 3, 9 - k, 1))
  }) as Triple
}
export function excelTint(base: string, tint: number) {
  if (!tint || !Number.isFinite(tint)) return base
  const [h, s, l] = hsl(channels(base))
  return hex(toRgb([h, s, tint < 0 ? l * (1 + tint) : l + (1 - l) * tint]))
}

const toLinear = (c: number) => (c <= 0.04045 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4)
const toGamma = (c: number) => (c <= 0.0031308 ? c * 12.92 : 1.055 * c ** (1 / 2.4) - 0.055)
const presets = new Map(
  Object.entries({
    black: "000000",
    white: "FFFFFF",
    red: "FF0000",
    blue: "0000FF",
    green: "008000",
    yellow: "FFFF00",
    cyan: "00FFFF",
    magenta: "FF00FF",
    gray: "808080",
    dkGray: "A9A9A9",
    ltGray: "D3D3D3",
    orange: "FFA500",
    purple: "800080",
    navy: "000080",
    teal: "008080",
    gold: "FFD700",
    lime: "00FF00",
    silver: "C0C0C0",
    maroon: "800000",
    aqua: "00FFFF",
    fuchsia: "FF00FF",
    olive: "808000",
    pink: "FFC0CB",
  })
)
const models = ["srgbClr", "schemeClr", "sysClr", "prstClr", "scrgbClr", "hslClr"]
export function color(
  parent: El | undefined,
  palette: Palette,
  placeholder?: string
): string | undefined {
  const node = children(parent).find((n) => models.includes(n.localName!))
  if (!node) return
  const value = attr(node, "val")
  let base: string | undefined
  switch (node.localName) {
    case "srgbClr":
      base = rgb(value)
      break
    case "sysClr":
      base = rgb(attr(node, "lastClr")) ?? (value === "window" ? "#FFFFFF" : "#000000")
      break
    case "prstClr":
      base = rgb(presets.get(value) ?? "")
      break
    case "schemeClr":
      base = value === "phClr" ? placeholder : palette.get(value)
      break
    case "scrgbClr":
      base = hex(["r", "g", "b"].map((k) => toGamma(percent(attr(node, k)))) as Triple)
      break
    case "hslClr":
      base = hex(
        toRgb([
          Number(attr(node, "hue")) / 21600000,
          percent(attr(node, "sat")),
          percent(attr(node, "lum")),
        ])
      )
      break
  }
  if (!base) return
  let triple = channels(base),
    alpha = base.length === 9 ? parseInt(base.slice(7), 16) / 255 : 1
  // Apply modifiers in document order and round only at the end.
  for (const step of children(node)) {
    const tag = step.localName!,
      raw = attr(step, "val"),
      v = percent(raw)
    const modify = (n: number) => (tag.endsWith("Mod") ? n * v : tag.endsWith("Off") ? n + v : v)
    if (tag.startsWith("alpha")) alpha = clamp(modify(alpha))
    else if (/^(lum|sat|hue)/.test(tag)) {
      const t = hsl(triple)
      if (tag.startsWith("lum")) t[2] = clamp(modify(t[2]))
      else if (tag.startsWith("sat")) t[1] = clamp(modify(t[1]))
      else t[0] = tag === "hueMod" ? t[0] * v : (tag === "hueOff" ? t[0] : 0) + Number(raw) / 21600000
      triple = toRgb(t)
    } else if (/^(red|green|blue)/.test(tag)) {
      const index = tag.startsWith("red") ? 0 : tag.startsWith("green") ? 1 : 2
      triple[index] = clamp(modify(triple[index]))
    } else if (tag === "comp") {
      const [h, s, l] = hsl(triple)
      triple = toRgb([h + 0.5, s, l])
    } else if (tag === "gray") {
      const [r, g, b] = triple,
        y = 0.22 * r + 0.72 * g + 0.06 * b
      triple = [y, y, y]
    } else {
      triple = triple.map((c) => {
        if (tag === "shade") return toGamma(toLinear(c) * v)
        if (tag === "tint") return toGamma(1 - (1 - toLinear(c)) * v)
        if (tag === "inv") return 1 - c
        if (tag === "gamma") return toGamma(c)
        if (tag === "invGamma") return toLinear(c)
        return c
      }) as Triple
    }
  }
  return hex(triple, alpha)
}

export function themeColors(scheme?: El, base?: Palette) {
  const palette = new Map(base ?? slots.map((slot, i) => [slot, "#" + defaults[i]] as const))
  for (const slot of slots) {
    const value = color(one(scheme, slot), palette)
    if (value) palette.set(slot, value)
  }
  return palette
}
export function mappedColors(base: Palette, map?: El) {
  const palette = new Map(base)
  const aliases: Record<string, string> = { bg1: "lt1", bg2: "lt2", tx1: "dk1", tx2: "dk2" }
  for (const k of [...slots, ...Object.keys(aliases)]) {
    const value = base.get(attr(map, k, aliases[k] ?? k))
    if (value) palette.set(k, value)
  }
  return palette
}
export function drawingFill(
  node: El | undefined,
  palette: Palette,
  placeholder?: string
): string | undefined {
  if (!node) return
  switch (node.localName) {
    case "noFill":
      return "transparent"
    case "solidFill":
      return color(node, palette, placeholder)
    case "pattFill":
      return (
        color(one(node, "fgClr"), palette, placeholder) ??
        color(one(node, "bgClr"), palette, placeholder)
      )
    case "gradFill": {
      const stops = children(one(node, "gsLst"), "gs")
        .map((stop) => {
          const value = color(stop, palette, placeholder)
          return { value, pos: clamp(percent(attr(stop, "pos"))) * 100 }
        })
        .filter((s) => !!s.value)
        .sort((a, b) => a.pos - b.pos)
      if (stops.length < 2) return stops[0]?.value
      const list = stops.map((s) => s.value + " " + s.pos + "%").join(", ")
      const angle = (Number(attr(one(node, "lin"), "ang")) || 0) / 60000 + 90
      return one(node, "path")
        ? "radial-gradient(" + list + ")"
        : "linear-gradient(" + angle + "deg, " + list + ")"
    }
  }
}
export function paint(parent: El | undefined, palette: Palette, placeholder?: string) {
  return drawingFill(
    children(parent).find((n) => ["solidFill", "noFill", "gradFill", "pattFill"].includes(n.localName!)),
    palette,
    placeholder
  )
}
