import { child, type Element } from '@office/ooxml'
import type { Frame, Instruction, Stroke } from '../model/drawing.ts'
import type { TickMark } from './chart-spec.ts'
import type { Dot } from './chart-scales.ts'
import { reach, type ChartWords } from './chart-words.ts'
import { strokeOf, type LookPainter } from './paint-looks.ts'
import { at, type DrawnAxis, type PlotSpace } from './plot-place.ts'
import { manual, tickLength } from './plot-space.ts'
import { errorsOf } from './series-analysis.ts'
import { extentOf } from './scale.ts'
import { curveOf, fitOf, movingAverage } from './trend-lines.ts'
import { themeShade } from './theme-colours.ts'

const paths = (path: string, stroke: Stroke | undefined): readonly Instruction[] =>
  path === '' || stroke === undefined ? [] : [{ kind: 'path', path, stroke }]
export function drawGrid(axis: DrawnAxis, { frame }: PlotSpace, looks: LookPainter): readonly Instruction[] {
  const usual = { line: { ...themeShade('tx1', looks.theme), opacity: 0.5 } },
    across = (list: readonly number[]): string =>
      list
        .filter((t) => t >= -1e-9 && t <= 1 + 1e-9)
        .map((t) =>
          axis.horizontal
            ? `M${frame.x + t * frame.width} ${frame.y}V${frame.y + frame.height}`
            : `M${frame.x} ${frame.y + frame.height - t * frame.height}H${frame.x + frame.width}`,
        )
        .join('')
  const { grid, minorGrid } = axis.axis
  return [
    ...(minorGrid === undefined ? [] : paths(across(axis.minor), strokeOf(minorGrid.look, looks.theme, usual))),
    ...(grid === undefined ? [] : paths(across(axis.ticks), strokeOf(grid.look, looks.theme, usual))),
  ]
}
function marks(axis: DrawnAxis, frame: Frame, list: readonly number[], kind: TickMark, long: number): string {
  const inward = kind === 'in' || kind === 'cross' ? long : 0,
    outward = kind === 'out' || kind === 'cross' ? long : 0,
    sign = axis.end === 'low' ? 1 : -1
  if (kind === 'none') return ''
  return list
    .filter((t) => t >= -1e-9 && t <= 1 + 1e-9)
    .map((t) => {
      if (axis.horizontal) {
        const x = frame.x + t * frame.width,
          y = frame.y + frame.height - axis.stands * frame.height
        return `M${x} ${y - sign * inward}V${y + sign * outward}`
      }
      const y = frame.y + frame.height - t * frame.height,
        x = frame.x + axis.stands * frame.width
      return `M${x + sign * inward} ${y}H${x - sign * outward}`
    })
    .join('')
}
export function drawAxis(
  axis: DrawnAxis,
  { frame }: PlotSpace,
  whole: Frame,
  words: ChartWords,
  looks: LookPainter,
): readonly Instruction[] {
  const out: Instruction[] = [],
    { band, horizontal } = axis,
    own = axis.axis,
    stroke = strokeOf(own.look, looks.theme, { line: { ...themeShade('tx1', looks.theme), opacity: 0.5 } }),
    away = axis.end === 'low' ? 1 : -1
  if (!own.hidden) {
    const line = horizontal
      ? `M${frame.x} ${frame.y + frame.height - axis.stands * frame.height}H${frame.x + frame.width}`
      : `M${frame.x + axis.stands * frame.width} ${frame.y}V${frame.y + frame.height}`
    out.push(
      ...paths(
        `${line}${marks(axis, frame, axis.minor, own.minorMarks, tickLength / 2)}${marks(axis, frame, axis.ticks, own.marks, tickLength)}`,
        stroke,
      ),
    )
  }
  const start = 4 + axis.clear + (own.marks === 'out' || own.marks === 'cross' ? tickLength : 0),
    outer = band.rowHeight === 0 ? 0 : band.rowHeight + 4,
    middle = band.depth - outer
  const base = horizontal
    ? frame.y + frame.height - axis.labelsAt * frame.height
    : frame.x + axis.labelsAt * frame.width
  for (const { at: t, written } of band.labels) {
    if (t < -1e-9 || t > 1 + 1e-9) continue
    if (horizontal) {
      const x = frame.x + t * frame.width,
        y = base + away * start,
        side = axis.end === 'low' ? 'start' : 'end'
      out.push(
        ...(band.turn === 0
          ? words.put(written, x, y, 'middle', side)
          : words.put(
              written,
              x,
              y + away * (Math.abs(band.turn) === 90 ? 0 : 3),
              band.turn < 0 === (axis.end === 'low') ? 'end' : 'start',
              'middle',
              band.turn,
            )),
      )
    } else {
      const y = frame.y + frame.height - t * frame.height,
        x = base - away * start
      out.push(
        ...words.put(
          written,
          band.turn === 0 ? x : x - (away * reach(written, band.turn).width) / 2,
          y,
          band.turn === 0 ? (axis.end === 'low' ? 'end' : 'start') : 'middle',
          'middle',
          band.turn,
        ),
      )
    }
  }
  for (const { from, to, written } of band.outer) {
    const a = Math.min(from, to),
      b = Math.max(from, to)
    if (horizontal) {
      const y = base + away * (start + middle + 2),
        low = base + away * (start + band.depth)
      out.push(
        ...words.put(written, frame.x + ((a + b) / 2) * frame.width, y, 'middle', axis.end === 'low' ? 'start' : 'end'),
        ...paths(`M${frame.x + a * frame.width} ${base}V${low}M${frame.x + b * frame.width} ${base}V${low}`, stroke),
      )
    } else {
      const x = base - away * (start + middle + 2 + written.height / 2),
        far = base - away * (start + band.depth)
      out.push(
        ...words.put(written, x, frame.y + frame.height - ((a + b) / 2) * frame.height, 'middle', 'middle', -90),
        ...paths(
          `M${base} ${frame.y + frame.height - a * frame.height}H${far}M${base} ${frame.y + frame.height - b * frame.height}H${far}`,
          stroke,
        ),
      )
    }
  }
  return [...out, ...drawTitle(axis, frame, whole, words, base, start)]
}
function drawTitle(
  axis: DrawnAxis,
  frame: Frame,
  whole: Frame,
  words: ChartWords,
  base: number,
  start: number,
): readonly Instruction[] {
  const { title, unit, band, horizontal } = axis,
    away = axis.end === 'low' ? 1 : -1,
    edge = horizontal
      ? axis.end === 'low'
        ? Math.max(base + start + band.depth, frame.y + frame.height + 4)
        : Math.min(base - start - band.depth, frame.y - 4)
      : axis.end === 'low'
        ? Math.min(base - start - band.depth, frame.x - 4)
        : Math.max(base + start + band.depth, frame.x + frame.width + 4),
    out: Instruction[] = []
  let far = 0
  if (unit !== undefined) {
    out.push(
      ...(horizontal
        ? words.put(unit, frame.x + frame.width, edge + away, 'end', axis.end === 'low' ? 'start' : 'end')
        : words.put(unit, edge - away * (unit.height / 2 + 1), frame.y + unit.width / 2, 'middle', 'middle', -90)),
    )
    far = unit.height + 2
  }
  if (title === undefined) return out
  const size = reach(title.written, title.turn),
    x = manual(title.layout, 'c:x'),
    y = manual(title.layout, 'c:y')
  if (x !== undefined && y !== undefined)
    return [
      ...out,
      ...words.put(
        title.written,
        whole.x + x * whole.width + size.width / 2,
        whole.y + y * whole.height + size.height / 2,
        'middle',
        'middle',
        title.turn,
      ),
    ]
  return [
    ...out,
    ...(horizontal
      ? words.put(
          title.written,
          frame.x + frame.width / 2,
          edge + away * (far + 4 + size.height / 2),
          'middle',
          'middle',
          title.turn,
        )
      : words.put(
          title.written,
          edge - away * (far + 4 + size.width / 2),
          frame.y + frame.height / 2,
          'middle',
          'middle',
          title.turn,
        )),
  ]
}
const bends = 48
export interface Trended {
  readonly kept: readonly Element[]
  readonly spots: readonly (Dot & { readonly row: number })[]
  readonly curved: boolean
  readonly placed: (dot: Dot) => Dot | undefined
  readonly count?: (x: number) => number
}
export function drawTrends(
  { kept, spots, curved, placed, count = (x) => x }: Trended,
  looks: LookPainter,
  plot: PlotSpace,
): readonly Instruction[] {
  return kept.flatMap((e): readonly Instruction[] => {
    if (e.name === 'c:errBars') {
      const errors = errorsOf(e)
      if (errors === undefined) {
        looks.note('This type of error bar is left out')
        return []
      }
      const stroke = strokeOf(errors.look, looks.theme, { line: themeShade('tx1', looks.theme), width: 1 })
      return spots.flatMap(({ row, x, y }) => {
        const ends = errors.interval(row, y)
        if (ends === undefined) return []
        const low = placed({ x, y: ends.low }),
          high = placed({ x, y: ends.high })
        if (low === undefined || high === undefined) return []
        const a = at(plot, low.x, low.y),
          b = at(plot, high.x, high.y)
        const cap = (p: Dot): string =>
          !errors.caps ? '' : plot.flat ? 'M' + p.x + ' ' + (p.y - 3) + 'v6' : 'M' + (p.x - 3) + ' ' + p.y + 'h6'
        return paths('M' + a.x + ' ' + a.y + 'L' + b.x + ' ' + b.y + cap(a) + cap(b), stroke)
      })
    }
    if (e.name !== 'c:trendline') return []
    const fit = fitOf(e),
      ends = extentOf(spots.map((p) => p.x))
    if (fit === undefined || ends === undefined || ends.least === ends.most) return []
    const counted = spots.map((p) => ({ x: count(p.x), y: p.y })),
      curve = fit.kind === 'moving_average' ? undefined : curveOf(fit, counted)
    if (fit.kind !== 'moving_average' && curve === undefined) {
      looks.note('A trend line that these numbers do not allow is left out')
      return []
    }
    const parts = curved || fit.kind !== 'linear' ? bends : 1,
      dots =
        curve === undefined
          ? movingAverage(spots, fit.over)
          : Array.from({ length: parts + 1 }, (_, i) => {
              const x = ends.least * (1 - i / parts) + ends.most * (i / parts)
              return { x, y: curve(count(x)) ?? Number.NaN }
            })
    const way = dots.map((dot) => {
      const spot = Number.isFinite(dot.y) ? placed(dot) : undefined
      return spot === undefined ? undefined : at(plot, spot.x, spot.y)
    })
    return paths(
      way.flatMap((p, i) => (p === undefined ? [] : [`${way[i - 1] === undefined ? 'M' : 'L'}${p.x} ${p.y}`])).join(''),
      strokeOf(child(e, 'c:spPr'), looks.theme, { line: themeShade('tx1', looks.theme), width: 1.5 }),
    )
  })
}
