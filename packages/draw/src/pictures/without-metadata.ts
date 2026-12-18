import { BrokenXml, bytesOfText, elementsOf, isElement, readXml, textOfBytes, withAttributes, withChildren, writeXml, type Element } from '@office/ooxml'
import { pictureKind } from './picture-kind.ts'

type Part = readonly [from: number, to: number]
const text = (bytes: Uint8Array, from: number, size: number): string => Array.from(bytes.subarray(from, from + size), (b) => String.fromCharCode(b)).join('')
function joined(parts: readonly Uint8Array[]): Uint8Array {
  const all = new Uint8Array(parts.reduce((sum, p) => sum + p.length, 0))
  let at = 0
  for (const p of parts) { all.set(p, at); at += p.length }
  return all
}
const picked = (bytes: Uint8Array, parts: readonly Part[]): Uint8Array => joined(parts.map(([from, to]) => bytes.subarray(from, to)))

const keptChunks: ReadonlySet<string> = new Set(['IHDR', 'PLTE', 'IDAT', 'IEND', 'tRNS', 'cHRM', 'gAMA', 'iCCP', 'sBIT', 'sRGB', 'cICP', 'bKGD', 'pHYs', 'acTL', 'fcTL', 'fdAT'])
function png(bytes: Uint8Array): Uint8Array | undefined {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength), parts: Part[] = [[0, 8]]
  for (let at = 8; at + 12 <= bytes.length;) {
    const name = text(bytes, at + 4, 4), end = at + 12 + view.getUint32(at)
    if (end > bytes.length) return undefined
    if (keptChunks.has(name)) parts.push([at, end])
    if (name === 'IEND') return picked(bytes, parts)
    at = end
  }
  return undefined
}

function turnIn(bytes: Uint8Array, from: number, to: number): number {
  const view = new DataView(bytes.buffer, bytes.byteOffset + from, to - from), little = view.byteLength > 8 && view.getUint16(0) === 0x4949
  if (view.byteLength < 14) return 1
  const first = view.getUint32(4, little), count = first + 2 <= view.byteLength ? view.getUint16(first, little) : 0
  for (let i = 0, at = first + 2; i < count && at + 12 <= view.byteLength; i++, at += 12) if (view.getUint16(at, little) === 0x0112) return view.getUint16(at + 8, little)
  return 1
}
const turned = (turn: number): Uint8Array => Uint8Array.from([0xff, 0xe1, 0, 34, 0x45, 0x78, 0x69, 0x66, 0, 0, 0x4d, 0x4d, 0, 0x2a, 0, 0, 0, 8, 0, 1, 1, 0x12, 0, 3, 0, 0, 0, 1, 0, turn, 0, 0, 0, 0, 0, 0])
function jpeg(bytes: Uint8Array): Uint8Array | undefined {
  const parts: Uint8Array[] = [Uint8Array.from([0xff, 0xd8])]
  let turn = 1
  for (let at = 2; at + 4 <= bytes.length;) {
    if (bytes[at] !== 0xff) return undefined
    const mark = bytes[at + 1] ?? 0
    if (mark === 0xff) { at++; continue }
    if (mark === 0xd9) break
    const end = at + 2 + (bytes[at + 2] ?? 0) * 256 + (bytes[at + 3] ?? 0)
    if (end > bytes.length) return undefined
    if (mark === 0xe0 && text(bytes, at + 4, 5) === 'JFIF\0') parts.push(Uint8Array.from([0xff, 0xe0, 0, 16]), bytes.subarray(at + 4, at + 16), Uint8Array.from([0, 0]))
    else if (mark === 0xe1 && text(bytes, at + 4, 6) === 'Exif\0\0') turn = turnIn(bytes, at + 10, end)
    else if (mark === 0xe2 ? text(bytes, at + 4, 12) === 'ICC_PROFILE\0' : mark === 0xee || mark < 0xe0) parts.push(bytes.subarray(at, end))
    at = end
    if (mark !== 0xda) continue
    let stop = at
    while (stop + 1 < bytes.length && !(bytes[stop] === 0xff && bytes[stop + 1] !== 0 && !((bytes[stop + 1] ?? 0) >= 0xd0 && (bytes[stop + 1] ?? 0) <= 0xd7))) stop++
    parts.push(bytes.subarray(at, stop + 1 < bytes.length ? stop : bytes.length))
    at = stop
  }
  const [start = new Uint8Array(), ...rest] = parts
  return rest.length === 0 ? undefined : joined([start, ...(turn > 1 && turn <= 8 ? [turned(turn)] : []), ...rest, Uint8Array.from([0xff, 0xd9])])
}

const loops: ReadonlySet<string> = new Set(['NETSCAPE2.0', 'ANIMEXTS1.0'])
function gif(bytes: Uint8Array): Uint8Array | undefined {
  const table = (flags: number): number => ((flags & 0x80) === 0 ? 0 : 6 << (flags & 7)), start = 13 + table(bytes[10] ?? 0), parts: Part[] = [[0, start]]
  const blocks = (from: number): number => { let at = from; while (at < bytes.length && bytes[at] !== 0) at += 1 + (bytes[at] ?? 0); return at + 1 }
  for (let at = start; at < bytes.length;) {
    const kind = bytes[at], label = bytes[at + 1]
    if (kind === 0x3b) { parts.push([at, at + 1]); return picked(bytes, parts) }
    if (kind !== 0x21 && kind !== 0x2c) return undefined
    const end = kind === 0x21 ? blocks(at + 2) : blocks(at + 11 + table(bytes[at + 9] ?? 0))
    if (end > bytes.length) return undefined
    if (kind === 0x2c || label === 0xf9 || (label === 0xff && loops.has(text(bytes, at + 3, 11)))) parts.push([at, end])
    at = end
  }
  return undefined
}

const webpParts: ReadonlySet<string> = new Set(['VP8X', 'VP8 ', 'VP8L', 'ALPH', 'ANIM', 'ANMF', 'ICCP'])
function webp(bytes: Uint8Array): Uint8Array | undefined {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength), parts: Part[] = [[0, 12]]
  for (let at = 12; at + 8 <= bytes.length;) {
    const size = view.getUint32(at + 4, true), end = at + 8 + size + size % 2
    if (at + 8 + size > bytes.length) return undefined
    if (webpParts.has(text(bytes, at, 4))) parts.push([at, Math.min(end, bytes.length)])
    at = end
  }
  const made = picked(bytes, parts)
  new DataView(made.buffer).setUint32(4, made.length - 8, true)
  if (text(made, 12, 4) === 'VP8X') made[20] = (made[20] ?? 0) & ~0x0c
  return made
}

function emf(bytes: Uint8Array): Uint8Array | undefined {
  if (bytes.length < 88) return undefined
  const made = bytes.slice(), view = new DataView(made.buffer), size = view.getUint32(60, true) * 2, from = view.getUint32(64, true)
  if (size > 0 && from >= 88) made.fill(0, from, Math.min(made.length, from + size))
  view.setUint32(60, 0, true)
  view.setUint32(64, 0, true)
  return made
}

const notDrawn = /^(?:\w+:)?(?:metadata|script|title|desc|foreignObject|namedview)$|^(?:sodipodi|inkscape|rdf|cc|dc):/, ownInside = /^(?:#|data:image\/(?:png|jpeg|gif|webp);base64,)/
function drawnOnly(e: Element): Element {
  const kept = Object.fromEntries(Object.entries(e.attributes).filter(([name, value]) => notDrawn.test(`${name}:`) || /^on|^(?:sodipodi|inkscape):/.test(name) || (/(?:^|:)href$/.test(name) && !ownInside.test(value.trim()))).map(([name]) => [name, undefined]))
  return withChildren(withAttributes(e, kept), e.children.filter((c) => !isElement(c) || !notDrawn.test(c.name)).map((c) => (isElement(c) ? drawnOnly(c) : c)))
}
function svg(bytes: Uint8Array): Uint8Array | undefined {
  try { const tree = readXml(textOfBytes(bytes)); return elementsOf(tree).length === 0 ? undefined : bytesOfText(writeXml(drawnOnly(tree), false)) } catch (problem) {
    if (problem instanceof BrokenXml) return undefined
    throw problem
  }
}

export function withoutMetadata(bytes: Uint8Array): Uint8Array | undefined {
  switch (pictureKind(bytes)) {
    case 'png': return png(bytes)
    case 'jpeg': return jpeg(bytes)
    case 'gif': return gif(bytes)
    case 'webp': return webp(bytes)
    case 'emf': return emf(bytes)
    case 'wmf': return bytes
    case 'svg': return svg(bytes)
    case 'bmp': case 'tiff': case 'packed': case undefined: return undefined
  }
}
