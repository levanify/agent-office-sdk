import { isRefusal, record, refuse, type Refusal } from '@office/core'
import { pictureSize, type FontBook } from '@office/draw'
import { textOfBytes } from '@office/ooxml'
import { z } from 'zod'
import type { BoardReader } from '../model/frame.ts'
import { objectId } from '../model/spatial-index.ts'
import { crop, pages } from './pages.ts'

const scale = z.number().positive()
const rasterSpec = z.discriminatedUnion('format', [
  record({ format: z.literal('png'), bounds: crop, scale }),
  record({ format: z.literal('jpeg'), bounds: crop, scale, quality: z.int().min(1).max(100), background: z.string().regex(/^#[0-9A-Fa-f]{6}$/) }),
])
export type RasterSpec = z.input<typeof rasterSpec>
export interface RasterTile { readonly x: number; readonly y: number; readonly width: number; readonly height: number }
type Paint = (tile: RasterTile) => Uint8Array | Refusal
const closed = () => refuse('deleted', 'Open the board before exporting')
const invalid = () => refuse('invalid', 'Choose a representable crop, scale and output profile')
const badOutput = () => refuse('invalid', 'Return a complete image or document at the requested size')

function composite(width: number, height: number, paint: Paint, background?: string) {
  const pixels = new Uint8Array(width * height * 4)
  for (let y = 0; y < height; y += 256) {
    const rows = Math.min(256, height - y)
    for (let x = 0; x < width; x += 256) {
      const columns = Math.min(256, width - x)
      const tile = paint({ x, y, width: columns, height: rows })
      if (isRefusal(tile)) return tile
      if (!(tile instanceof Uint8Array) || tile.length !== columns * rows * 4) return badOutput()
      for (let row = 0; row < rows; row++) {
        pixels.set(tile.subarray(row * columns * 4, (row + 1) * columns * 4), ((row + y) * width + x) * 4)
      }
    }
  }
  if (background !== undefined) {
    const rgb = [1, 3, 5].map(start => Number.parseInt(background.slice(start, start + 2), 16))
    for (let index = 0; index < pixels.length; index += 4) {
      const alpha = pixels[index + 3] ?? 0
      for (let channel = 0; channel < 3; channel++) {
        const value = pixels[index + channel] ?? 0, paper = rgb[channel] ?? 0
        pixels[index + channel] = Math.round((value * alpha + paper * (255 - alpha)) / 255)
      }
      pixels[index + 3] = 255
    }
  }
  return pixels
}

function completeImage(bytes: Uint8Array, format: RasterSpec['format']) {
  if (format === 'jpeg') return bytes.at(-2) === 255 && bytes.at(-1) === 217 && bytes.some((byte, index) => byte === 255 && bytes[index + 1] === 218)
  if (bytes.length < 57) return false
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  if (view.getUint32(4) !== 0x0d0a1a0a) return false
  let data = false
  for (let at = 8; at + 12 <= bytes.length;) {
    const size = view.getUint32(at), kind = view.getUint32(at + 4)
    if (kind === 0x49444154 && size > 0) data = true
    if (kind === 0x49454e44) return data && size === 0 && at + 12 === bytes.length && view.getUint32(at + 8) === 0xae426082
    at += 12 + size
  }
  return false
}

function completePdf(bytes: Uint8Array) {
  if (textOfBytes(bytes.subarray(0, 5)) !== '%PDF-') return false
  const end = /startxref\s+(\d+)\s+%%EOF\s*$/.exec(textOfBytes(bytes.subarray(-128)))
  if (end === null) return false
  const offset = Number(end[1])
  if (!Number.isSafeInteger(offset) || offset < 8 || offset >= bytes.length) return false
  const section = textOfBytes(bytes.subarray(offset, offset + 512))
  return /^xref\s/.test(section) || /^\d+\s+\d+\s+obj\s*<<[^]*?\/Type\s*\/XRef\b/.test(section)
}

export function raster(state: BoardReader | undefined, input: RasterSpec, fonts: FontBook) {
  if (state === undefined) return closed()
  const spec = rasterSpec.safeParse(input)
  if (!spec.success) return invalid()
  const { bounds, scale, format } = spec.data
  const width = Math.ceil(bounds.width * scale), height = Math.ceil(bounds.height * scale)
  if (width < 1 || height < 1 || width > 16000 || height > 16000 || width * height > 60000000) return invalid()
  const output = pages(state, [{ bounds, title: state.title, scale }], fonts)
  if (isRefusal(output)) return output
  const jpeg = spec.data.format === 'jpeg' ? spec.data : undefined
  return Object.freeze({
    pages: output, width, height, format, quality: jpeg?.quality,
    compose: (paint: Paint) => composite(width, height, paint, jpeg?.background),
    finish: (bytes: Uint8Array) => {
      if (!(bytes instanceof Uint8Array)) return badOutput()
      const size = pictureSize(bytes)
      if (size?.type !== 'image/' + format || size.across !== width || size.down !== height || !completeImage(bytes, format)) return badOutput()
      return { bytes: new Uint8Array(bytes), width, height, type: size.type }
    },
  })
}

const document = record({ bytes: z.instanceof(Uint8Array), count: z.int().positive() })
export function pdf(state: BoardReader | undefined, frames: readonly string[], points: number, fonts: FontBook) {
  if (state === undefined) return closed()
  const ids = z.array(objectId).min(1).max(100).safeParse(frames)
  if (!scale.safeParse(points).success || !ids.success || new Set(ids.data).size !== ids.data.length) return invalid()
  const plan = []
  for (const id of ids.data) {
    const frame = state.frames.get(id)
    if (frame === undefined || frame.parent !== null || frame.hidden) return refuse('not_allowed', 'Choose visible top-level frames')
    const { x, y, width, height } = frame
    if (width * points < 1 || height * points < 1 || Math.max(width, height) * points > 14400) return invalid()
    plan.push({ root: id, title: frame.label, scale: points, bounds: { x, y, width, height } })
  }
  const output = pages(state, plan, fonts)
  if (isRefusal(output)) return output
  return Object.freeze({
    pages: output,
    finish: (result: { readonly count: number; readonly bytes: Uint8Array }) => {
      const parsed = document.safeParse(result)
      if (!parsed.success || parsed.data.count !== plan.length) return badOutput()
      const { bytes, count } = parsed.data
      if (!completePdf(bytes)) return badOutput()
      return { type: 'application/pdf', count, bytes: new Uint8Array(bytes) }
    },
  })
}
