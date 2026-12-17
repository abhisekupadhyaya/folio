export type Format = "csv" | "tsv" | "xlsx" | "docx" | "pptx"
export type Theme = "system" | "light" | "dark" | "oled"
export interface Sheet {
  name: string
  rows: number
  cols: number
}
export type Grid = { kind: "grid"; sheets: Sheet[]; delimiter?: string }
export type Align = "left" | "center" | "right"
export type Run = {
  text: string
  bold?: boolean
  italic?: boolean
  underline?: boolean
  color?: string
  size?: number
}
export type Paragraph = {
  id: number
  style: string
  align: Align
  runs: Run[]
  table?: string
  images?: string[]
  locked?: boolean
}
export type Writer = { kind: "write"; paragraphs: Paragraph[]; media: Record<string, string> }
export type Shape = {
  id: number
  kind: "text" | "rect" | "ellipse" | "image"
  x: number
  y: number
  w: number
  h: number
  text: string
  size: number
  bold: boolean
  italic: boolean
  align: Align
  fill: string
  color: string
  image?: string
}
export type Slide = { ref: number; background: string; shapes: Shape[] }
export type Deck = {
  kind: "slides"
  width: number
  height: number
  slides: Slide[]
  media: Record<string, string>
}
export type Model = Grid | Writer | Deck
export type Value = string | Paragraph | number[] | Slide[] | null
export type Patch = [string, Value][]
export type Changes = Map<string, Value>
export type Cell = { s: number; r: number; c: number }
export const key = (s: number, r: number, c: number) => s + ":" + r + ":" + c
export function letter(c: number): string {
  return (c >= 26 ? letter(Math.floor(c / 26) - 1) : "") + String.fromCharCode(65 + (c % 26))
}
export function address(text: string) {
  const m = /^([A-Z]+)([1-9]\d*)$/.exec(text.toUpperCase())
  if (!m) return
  return { r: Number(m[2]) - 1, c: [...m[1]].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1 }
}
