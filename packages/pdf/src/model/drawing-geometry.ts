import { transform, type Box, type PageSpace } from './page-space.ts'
import type { Figure, Figures } from './page-drawing.ts'

interface Point {
  readonly x: number
  readonly y: number
}
interface Segment {
  readonly from: Point
  readonly to: Point
  readonly width: number
}
const letters: Readonly<Record<string, string>> = Object.freeze({
  '0': '02860',
  '1': '147',
  '2': '025368',
  '3': '0286 35',
  '4': '035 28',
  '5': '203586',
  '6': '206853',
  '7': '027',
  '8': '02860 35',
  '9': '035286 02',
  '-': '35',
  A: '6028 35',
  C: '2068',
  D: '6015876',
  E: '2068 35',
  F: '602 34',
  I: '02 17 68',
  P: '60253',
  R: '60253 48',
  T: '02 17',
  V: '072',
})
function stampLines(
  figure: Extract<Figure, { readonly kind: 'stamp' }>,
  line: (from: Point, to: Point, width: number) => void,
) {
  const { x, y, width, height } = figure.box
  const size = Math.min(width / 23, height / 10)
  const edge = Math.min(2, size * 0.6)
  const point = (a: number, b: number) => ({ x: x + a, y: y + b })
  const rectangle = [
    point(edge, edge),
    point(width - edge, edge),
    point(width - edge, height - edge),
    point(edge, height - edge),
  ]
  for (const [i, from] of rectangle.entries()) {
    const to = rectangle[(i + 1) % 4]
    if (to !== undefined) line(from, to, edge)
  }
  for (const [text, shift, scale] of [
    [figure.template, -3.5, 1.3],
    [figure.date, 1, 1],
  ] as const) {
    const step = size * scale
    const left = (width - (text.length * 2 - 1) * step) / 2
    for (const [index, c] of Array.from(text).entries()) {
      const at = (n: number) =>
        point(left + (2 * index + (n % 3) / 2) * step, height / 2 + shift * size + Math.floor(n / 3) * step)
      for (const path of (letters[c] ?? '').split(' ')) {
        const sequence = Array.from(path, Number)
        for (const [i, n] of sequence.entries()) {
          const next = sequence[i + 1]
          if (next !== undefined) line(at(n), at(next), step * 0.16)
        }
      }
    }
  }
}
function native(sheet: PageSpace, { x, y }: Point): Point {
  const [a, b, c, d, e, f] = transform(sheet, 1, 0, 0)
  const det = a * d - b * c
  return { x: ((x - e) * d - (y - f) * c) / det, y: ((y - f) * a - (x - e) * b) / det }
}
export function geometry(figure: Figure) {
  const { sheet } = figure
  const lines: Segment[] = []
  const paths: Point[][] = []
  const line = (p: Point, q: Point, width: number) => {
    lines.push({ from: native(sheet, p), to: native(sheet, q), width: width / sheet.unit })
  }
  let corners: Point[]
  if (figure.kind === 'ink') {
    const margin = figure.stroke.width / 2
    const samples = figure.paths.flat()
    const x = samples.map((p) => p.x),
      y = samples.map((p) => p.y)
    corners = [
      { x: Math.min(...x) - margin, y: Math.min(...y) - margin },
      { x: Math.max(...x) + margin, y: Math.max(...y) + margin },
    ]
    for (const row of figure.paths) {
      paths.push(row.map((p) => native(sheet, p)))
      for (const [i, p] of row.entries()) {
        const q = row[i + 1]
        if (q !== undefined) line(p, q, figure.stroke.width * Math.max(0.25, (p.pressure + q.pressure) / 2))
      }
    }
  } else {
    const { x, y, width, height } = figure.box
    corners = [
      { x, y },
      { x: x + width, y: y + height },
    ]
    stampLines(figure, line)
  }
  const points = corners.map((p) => native(sheet, p))
  const x = points.map((p) => p.x),
    y = points.map((p) => p.y)
  const bounds: Box = { left: Math.min(...x), bottom: Math.min(...y), right: Math.max(...x), top: Math.max(...y) }
  return { lines, paths, bounds, color: figure.kind === 'ink' ? figure.stroke.color : '#AC2136' }
}
export function annotations(
  entries: Figures,
  targets: readonly Figure['target'][],
  pages: ReadonlyMap<Figure['target'], PageSpace>,
) {
  const order = new Map(targets.map((id, i) => [id, i + 1]))
  return [...entries.values()].map(({ figure }) => {
    const { id, target, kind, sheet } = figure
    const page = order.get(target) ?? 0
    const [a, b, c, d, e, f] = transform(pages.get(target) ?? sheet, 1, 0, 0)
    const visible = (p: Point) => {
      const { x, y } = native(sheet, p)
      return { x: a * x + c * y + e, y: b * x + d * y + f }
    }
    if (kind === 'ink')
      return {
        id,
        page,
        kind,
        stroke: figure.stroke,
        paths: figure.paths.map((row) => row.map((p) => ({ ...visible(p), pressure: p.pressure }))),
      }
    const { x, y, width, height } = figure.box
    const p = visible({ x, y }),
      q = visible({ x: x + width, y: y + height })
    return {
      id,
      page,
      kind,
      template: figure.template,
      date: figure.date,
      box: { x: Math.min(p.x, q.x), y: Math.min(p.y, q.y), width: Math.abs(p.x - q.x), height: Math.abs(p.y - q.y) },
      verified: false as const,
    }
  })
}
export type PdfAnnotation = ReturnType<typeof annotations>[number]
