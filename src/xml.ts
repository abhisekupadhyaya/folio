import { DOMParser, XMLSerializer, type Element as El } from "@xmldom/xmldom"
import { zipSync, unzipSync, type Unzipped } from "fflate"
import { posix } from "node:path"
export type { El }
export type Parts = Unzipped
export const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
export const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
export const A = "http://schemas.openxmlformats.org/drawingml/2006/main"
export const P = "http://schemas.openxmlformats.org/presentationml/2006/main"

export function unpack(bytes: Buffer) {
  let total = 0,
    count = 0
  const parts = unzipSync(bytes, {
    filter: (f) => {
      total += f.originalSize
      if (++count > 10000 || total > 128 * 1024 * 1024 || f.originalSize > 32 * 1024 * 1024)
        throw Error("Office package exceeds Folio's unpacked size limit.")
      if (f.name.includes("..") || f.name.startsWith("/") || f.name in Object.prototype)
        throw Error("Invalid archive entry.")
      if (/_xmlsignatures|vbaproject\.bin/i.test(f.name))
        throw Error("Digitally signed or macro-enabled files cannot be edited.")
      return true
    },
  })
  if (!parts["[Content_Types].xml"]) throw Error("Expected an unencrypted Office Open XML document.")
  return parts
}
export const pack = (parts: Parts) => Buffer.from(zipSync(parts, { level: 5 }))
export function xml(bytes: Uint8Array | undefined) {
  if (!bytes) throw Error("A required Office part is missing.")
  const src = new TextDecoder("utf-8", { fatal: true }).decode(bytes)
  if (/<!DOCTYPE|<!ENTITY/i.test(src)) throw Error("DTD and entity declarations are unsupported.")
  const doc = new DOMParser({
    locator: false,
    onError: (level, message) => {
      // UTF-8 decoding above is fatal. A literal U+FFFD in validated input
      // is workbook data, even when the parser suspects a decoding problem.
      if (level === "warning" && message.startsWith("Unicode replacement character detected")) return
      throw Error("Invalid Office XML: " + message)
    },
  }).parseFromString(src, "application/xml")
  return doc.documentElement!
}
export const serialize = (node: El) => Buffer.from(new XMLSerializer().serializeToString(node))
export const all = (node: El | undefined, tag: string): El[] =>
  node ? Array.from(node.getElementsByTagNameNS("*", tag)) : []
export const children = (node?: El, tag?: string): El[] =>
  node
    ? Array.from(node.childNodes).filter(
        (el): el is El => el.nodeType === 1 && (!tag || el.localName === tag)
      )
    : []
export const one = (node: El | undefined, tag: string) => children(node, tag)[0] as El | undefined
export const attr = (el: El | undefined, name: string, def = "") => el?.getAttribute(name) ?? def
export const relId = (el: El) => el.getAttributeNS(R, "id") ?? ""
export function add(
  parent: El,
  tag: string,
  attrs: Record<string, string | number> = {},
  ns = parent.namespaceURI,
  before: El | null = null
) {
  const el = parent.ownerDocument!.createElementNS(ns, tag)
  for (const [name, value] of Object.entries(attrs)) {
    if (name.startsWith("w:")) el.setAttributeNS(W, name, String(value))
    else if (name.startsWith("r:")) el.setAttributeNS(R, name, String(value))
    else el.setAttribute(name, String(value))
  }
  parent.insertBefore(el, before)
  return el
}
export const remove = (el?: El) => el?.parentNode?.removeChild(el)
export const relPath = (part: string) =>
  posix.join(posix.dirname(part), "_rels", posix.basename(part) + ".rels")
export function relations(parts: Parts, path: string) {
  const links = new Map<string, string>()
  const file = parts[relPath(path)]
  if (file)
    for (const link of children(xml(file), "Relationship")) {
      const target = attr(link, "Target")
      if (attr(link, "TargetMode") !== "External" && target)
        links.set(attr(link, "Id"), posix.resolve("/", posix.dirname(path), target).slice(1))
    }
  return links
}
export function relatedPart(parts: Parts, path: string | undefined, kind: string) {
  if (!path) return
  const bytes = parts[relPath(path)]
  if (!bytes) return
  const relationship = children(xml(bytes), "Relationship").find(
    (node) => attr(node, "Type").endsWith("/" + kind) && attr(node, "TargetMode") !== "External"
  )
  const target = attr(relationship, "Target")
  if (target) return posix.resolve("/", posix.dirname(path), target).slice(1)
}
export function media(
  parts: Parts,
  links: Map<string, string>,
  images: Record<string, string>,
  blip?: El
) {
  const path = links.get(blip?.getAttributeNS(R, "embed") ?? "")
  if (!path || !parts[path] || !/\.(png|jpe?g|gif|webp)$/i.test(path)) return
  const ext = path.split(".").pop()!.toLowerCase().replace(/^jpg$/, "jpeg")
  images[path] ??= "data:image/" + ext + ";base64," + Buffer.from(parts[path]).toString("base64")
  return path
}
export function safeText(text: string) {
  if (/[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]/.test(text))
    throw Error("Unsupported control character in text.")
  return text
}
