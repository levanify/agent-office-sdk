import { BrokenXml, bytesOfText, readXml, strictUtf8, writeXml, type Element } from '@office/ooxml'

export interface VectorArt {
  readonly width: number
  readonly height: number
  readonly bytes: Uint8Array
}
export const vectorLimit = 1024 * 1024
const dimension = (value: string | undefined): number => {
  if (value === undefined || !/^\d{1,4}(?:px)?$/.test(value)) return 0
  const n = Number.parseInt(value, 10)
  return n <= 4096 ? n : 0
}
const number = /^[-+]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][-+]?\d+)?$/
const coordinate = (value: string): boolean => number.test(value) && Math.abs(Number(value)) <= 1000000
const shapes: ReadonlyMap<string, readonly string[]> = new Map([
  ['svg', ['width', 'height', 'viewBox', 'xmlns']],
  ['g', []],
  ['path', ['d']],
  ['rect', ['x', 'y', 'width', 'height', 'rx', 'ry']],
  ['circle', ['cx', 'cy', 'r']],
  ['ellipse', ['cx', 'cy', 'rx', 'ry']],
  ['line', ['x1', 'y1', 'x2', 'y2']],
  ['polygon', ['points']],
  ['polyline', ['points']],
])
function accepts(shape: string, name: string, value: string, fields: readonly string[]): boolean {
  switch (name) {
    case 'fill':
    case 'stroke':
      return /^(?:none|transparent|[a-zA-Z]+|#(?:[0-9a-fA-F]{3}|[0-9a-fA-F]{6}))$/.test(value)
    case 'fill-rule':
      return value === 'evenodd' || value === 'nonzero'
    case 'stroke-linecap':
      return ['butt', 'round', 'square'].includes(value)
    case 'stroke-linejoin':
      return ['miter', 'round', 'bevel'].includes(value)
    case 'opacity':
    case 'fill-opacity':
    case 'stroke-opacity':
      return coordinate(value) && Number(value) >= 0 && Number(value) <= 1
    case 'stroke-width':
      return coordinate(value) && Number(value) >= 0
  }
  if (!fields.includes(name)) return false
  if (shape === 'svg') {
    if (name === 'xmlns') return value === 'http://www.w3.org/2000/svg'
    if (name === 'viewBox') {
      const view = value.trim().split(/[ ,\t\n\r]+/)
      return view.length === 4 && view.every(coordinate) && Number(view[2]) > 0 && Number(view[3]) > 0
    }
    return dimension(value) > 0
  }
  if (name === 'points') {
    const points = value.trim().split(/[ ,\t\n\r]+/)
    return points.length >= 4 && points.length % 2 === 0 && points.every(coordinate)
  }
  if (name === 'd')
    return (
      /^[Mm][MmLlHhVvCcSsQqTtAaZz0-9eE.,+\- \t\r\n]+$/.test(value.trim()) &&
      (value.match(/[-+]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][-+]?\d+)?/g) ?? []).every(coordinate)
    )
  return coordinate(value)
}
function simple(root: Element): boolean {
  let count = 0,
    drawings = 0
  const accepted = (item: Element, depth: number): boolean => {
    if (depth > 32 || ++count > 1024 || (item.name === 'svg') !== (depth === 1)) return false
    const fields = shapes.get(item.name)
    if (
      fields === undefined ||
      !Object.entries(item.attributes).every(([name, value]) => accepts(item.name, name, value, fields))
    )
      return false
    const container = item.name === 'svg' || item.name === 'g'
    if (!container) drawings++
    return item.children.every((node) =>
      typeof node === 'string' ? node.trim() === '' : container && accepted(node, depth + 1),
    )
  }
  return accepted(root, 1) && drawings > 0
}
export function vectorArt(bytes: Uint8Array | undefined): VectorArt | undefined {
  if (bytes === undefined || bytes.length > vectorLimit) return undefined
  const source = strictUtf8(bytes)
    ?.trim()
    .replace(/^<\?xml\s+version=["']1\.0["'](?:\s+encoding=["']UTF-8["'])?\s*\?>/i, '')
  if (
    source === undefined ||
    /<[!?]/.test(source) ||
    bytes.some((byte) => byte < 32 && byte !== 9 && byte !== 10 && byte !== 13)
  )
    return undefined
  try {
    const root = readXml(source)
    const width = dimension(root.attributes['width']),
      height = dimension(root.attributes['height'])
    if (root.attributes['xmlns'] === undefined || width === 0 || height === 0 || !simple(root)) return undefined
    const clean = bytesOfText(writeXml(root, false))
    return clean.length > vectorLimit ? undefined : { width, height, bytes: clean }
  } catch (error) {
    if (error instanceof BrokenXml) return undefined
    throw error
  }
}
