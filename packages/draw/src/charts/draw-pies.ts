import { sliceAngle } from './slice-pin.ts'
import type { Mark } from './draw-bars.ts'
import type { Frame, Instruction } from '../model/drawing.ts'
import { arcFrom } from '../layout/shape-path.ts'
import { cosine, sine } from '../layout/turning.ts'
import type { Labels, Line, Plot } from './chart-spec.ts'
import { numberAt } from './chart-scales.ts'
import type { Asked, LabelPainter, ReadyLabel } from './draw-data-labels.ts'
import { labelTextsOf } from './formats-of-values.ts'
import { strokeOf, type LookPainter } from './paint-looks.ts'
import { looksOf } from './point-looks.ts'
import { isDark, themeShade } from './theme-colours.ts'
import { flatFill } from './paint-looks.ts'

type Round = Extract<Plot, { readonly kind: 'pie' | 'rings' }>
export interface Arc {
  readonly from: number
  readonly sweep: number
  readonly x: number
  readonly y: number
  readonly inner: number
  readonly outer: number
}
interface Slice extends Arc {
  readonly series: Line
  readonly row: number
  readonly key: number
  readonly share: number
}
export function slicePath({ x, y, inner, outer, from, sweep }: Arc): string {
  const start = from - 90,
    c = cosine(start),
    s = sine(start),
    whole = sweep >= 359.999,
    turn = whole ? 359.99 : sweep,
    arc = arcFrom(x + c * outer, y + s * outer, outer, outer, start, turn)
  if (inner === 0)
    return whole
      ? `M${x + c * outer} ${y + s * outer}${arc.path}Z`
      : `M${x} ${y}L${x + c * outer} ${y + s * outer}${arc.path}Z`
  const end = start + turn,
    back = arcFrom(x + cosine(end) * inner, y + sine(end) * inner, inner, inner, end, -turn)
  return `M${x + c * outer} ${y + s * outer}${arc.path}${whole ? 'Z' : ''}${whole ? 'M' : 'L'}${x + cosine(end) * inner} ${y + sine(end) * inner}${back.path}Z`
}
function slicesOf(
  series: Line,
  keys: readonly number[],
  turned: number,
  at: Pick<Slice, 'x' | 'y' | 'inner' | 'outer'>,
): readonly Slice[] {
  const values = keys.map((_, row) => Math.abs(numberAt(series.values, row) ?? 0)),
    whole = values.reduce((sum, v) => sum + v, 0)
  let from = turned
  return values.flatMap((v, row) => {
    const share = whole === 0 ? 0 : v / whole,
      sweep = share * 360,
      slice: Slice = { ...at, series, row, key: keys[row] ?? row, from, sweep, share }
    from += sweep
    return v === 0 ? [] : [slice]
  })
}
const edge = (s: Slice, r: number): { readonly x: number; readonly y: number } => {
  const middle = s.from + s.sweep / 2 - 90
  return { x: s.x + cosine(middle) * r, y: s.y + sine(middle) * r }
}
function asked(s: Slice, place: string): Asked {
  if (place === 'ctr' || place === 'inEnd') {
    const p = edge(s, place === 'ctr' ? (s.inner + s.outer) / 2 + (s.inner === 0 ? s.outer * 0.1 : 0) : s.outer * 0.8)
    return { ...p, across: 'middle', down: 'middle' }
  }
  const p = edge(s, s.outer + 4),
    c = cosine(s.from + s.sweep / 2 - 90),
    n = sine(s.from + s.sweep / 2 - 90)
  return {
    ...p,
    across: c > 0.2 ? 'start' : c < -0.2 ? 'end' : 'middle',
    down: n > 0.6 ? 'start' : n < -0.6 ? 'end' : 'middle',
  }
}
interface Placed {
  readonly slice: Slice
  readonly label: ReadyLabel
  readonly outside: boolean
}
function roomFor<T extends { readonly p: Placed; readonly height: number }>(
  side: readonly T[],
  most: number,
): readonly T[] {
  let left = most
  const kept = new Set(
    side
      .toSorted((a, b) => b.p.slice.share - a.p.slice.share)
      .filter(({ height }, i) => {
        if (i > 0 && left < height) {
          left = 0
          return false
        }
        left -= height
        return true
      }),
  )
  return side.filter((s) => kept.has(s))
}
function spread(list: readonly Placed[], frame: Frame): readonly Placed[] {
  const out: Placed[] = []
  for (const right of [true, false]) {
    const side = roomFor(
      list
        .filter((p) => p.outside && !p.label.moved && p.label.at.x >= p.slice.x === right)
        .map((p) => ({
          p,
          height: p.label.written.height,
          top:
            p.label.at.y -
            p.label.written.height * (p.label.at.down === 'start' ? 0 : p.label.at.down === 'middle' ? 0.5 : 1),
        }))
        .sort((a, b) => a.top - b.top),
      frame.height,
    )
    let floor = frame.y
    const tops = side.map(({ top, height }) => {
      const t = Math.max(top, floor)
      floor = t + height
      return t
    })
    let ceiling = frame.y + frame.height
    for (let i = side.length - 1; i >= 0; i--) {
      const height = side[i]?.height ?? 0
      ceiling = Math.min(tops[i] ?? 0, ceiling - height)
      tops[i] = ceiling
    }
    side.forEach(({ p, height, top }, i) => {
      const { slice, label } = p,
        y = (tops[i] ?? 0) + height / 2,
        beside = Math.sqrt(Math.max(0, (slice.outer + 4) * (slice.outer + 4) - (y - slice.y) * (y - slice.y))),
        isMoved = Math.abs((tops[i] ?? 0) - top) > height / 4
      out.push({
        ...p,
        label: {
          ...label,
          at: isMoved
            ? {
                x: slice.x + (right ? 1 : -1) * Math.max(Math.abs(label.at.x - slice.x), beside),
                y,
                across: right ? 'start' : 'end',
                down: 'middle',
              }
            : { ...label.at, y, down: 'middle' },
        },
      })
    })
  }
  return [...out, ...list.filter((p) => !p.outside || p.label.moved)]
}
export interface PieParts {
  readonly marks: readonly Mark[]
  readonly instructions: readonly Instruction[]
  readonly labels: readonly Instruction[]
}
export function drawRound(
  plot: Round,
  from1904: boolean,
  area: Frame,
  fixed: boolean,
  looks: LookPainter,
  painter: LabelPainter,
): PieParts {
  const turned = plot.pin === undefined ? plot.turned : (sliceAngle(plot, plot.pin) ?? plot.turned)
  const keys = plot.rows.keys,
    all = plot.kind === 'pie' ? [plot.shown] : plot.series,
    labelled = plot.kind === 'pie' && plot.shown.labels !== undefined && !plot.shown.labels.gone,
    texts = keys.map((_, row) => labelTextsOf(plot.rows.labels, row, from1904))
  const readyFor = (slice: Slice): ReadyLabel | undefined => {
    const { series: s, row, key, share } = slice,
      fill = flatFill(
        looksOf(s, plot.varied, looks.theme).point(key, row).look,
        looks.theme,
        looksOf(s, plot.varied, looks.theme).point(key, row).usual,
      ),
      own: Labels | undefined = s.labels,
      place = own?.place,
      inside =
        plot.kind === 'rings' || place === 'centre' || place === 'inside_end' || (place === undefined && share > 0.08)
    return painter.ready(
      {
        series: s,
        name: s.name?.text ?? '',
        key,
        row,
        category: texts[row] ?? '',
        value: s.values,
        share,
        usual: plot.kind === 'rings' ? 'ctr' : 'bestFit',
        colour:
          inside && own?.words === undefined && fill !== undefined && isDark(fill.colour)
            ? themeShade('bg1', looks.theme).colour
            : undefined,
        place: (p) => asked(slice, p),
      },
      own,
    )
  }
  const centre = { x: area.x + area.width / 2, y: area.y + area.height / 2 },
    room = Math.min(area.width, area.height) / 2,
    trial = { ...centre, inner: 0, outer: room }
  const ready = (outer: number): readonly Placed[] => {
    const at = { ...centre, inner: 0, outer }
    return slicesOf(plotFirst(plot), keys, turned, at).flatMap((slice) => {
      const label = readyFor(slice)
      return label === undefined ? [] : [settle(slice, label)]
    })
  }
  const settle = (slice: Slice, label: ReadyLabel): Placed => {
    if (label.place !== 'bestFit') return { slice, label, outside: label.place === 'outEnd' }
    const long = ((slice.outer * slice.sweep) / 57.3) * 0.75,
      fits =
        label.written.width < slice.outer * 0.62 &&
        label.written.height < long &&
        label.written.width < Math.max(long, slice.outer * 0.4) &&
        slice.sweep > 18
    return { slice, label: { ...label, at: asked(slice, fits ? 'inEnd' : 'outEnd') }, outside: !fits }
  }
  let outer = room
  if (labelled && !fixed) {
    const beside = ready(trial.outer).filter((p) => p.outside),
      wide = Math.max(0, ...beside.map((p) => p.label.written.width)),
      high = Math.max(0, ...beside.map((p) => p.label.written.height))
    if (beside.length > 0)
      outer = Math.max(room * 0.45, Math.min(area.width / 2 - wide - 8, area.height / 2 - high - 4))
  }
  const most =
    Math.max(
      0,
      ...all.flatMap((s) => keys.map((key, row) => looksOf(s, plot.varied, looks.theme).point(key, row).apart)),
    ) / 100
  if (most > 0) outer /= 1 + most
  const hole = plot.kind === 'rings' ? (outer * plot.hole) / 100 : 0,
    ring = (outer - hole) / all.length,
    instructions: Instruction[] = [],
    labels: Placed[] = [],
    marks: Mark[] = []
  for (const [i, s] of all.entries()) {
    const painted = looksOf(s, plot.varied, looks.theme)
    for (const slice of slicesOf(s, keys, turned, {
      ...centre,
      inner: plot.kind === 'rings' ? hole + i * ring : 0,
      outer: plot.kind === 'rings' ? hole + (i + 1) * ring : outer,
    })) {
      const { look, usual, apart } = painted.point(slice.key, slice.row),
        away = edge(slice, (slice.outer * apart) / 100),
        moved = { ...slice, x: away.x, y: away.y }
      instructions.push(
        ...looks.shape(
          slicePath(moved),
          { x: centre.x - outer, y: centre.y - outer, width: 2 * outer, height: 2 * outer },
          look,
          { fill: usual },
        ),
      )
      const { x, y, outer: radius, inner, from, sweep, row } = moved
      marks.push({
        series: s.number,
        row,
        region: { x, y, radius, sector: { inner, from, sweep } },
        usual: 'ctr',
        place: (p) => asked(moved, p),
      })
      const label = readyFor(moved)
      if (label !== undefined)
        labels.push(plot.kind === 'pie' ? settle(moved, label) : { slice: moved, label, outside: false })
    }
  }
  return {
    instructions,
    marks,
    labels: spread(labels, area).flatMap((p) => [...leader(p, looks), ...painter.draw(p.label)]),
  }
}
const plotFirst = (plot: Round): Line => (plot.kind === 'pie' ? plot.shown : plot.series[0])
function leader({ slice, label, outside }: Placed, looks: LookPainter): readonly Instruction[] {
  const usual = asked(slice, 'outEnd'),
    from = edge(slice, slice.outer),
    { at } = label
  if (!(outside || label.moved) || Math.abs(usual.y - at.y) + Math.abs(usual.x - at.x) < label.written.height * 0.9)
    return []
  const stroke = strokeOf(undefined, looks.theme, { line: { ...themeShade('tx1', looks.theme), opacity: 0.4 } }),
    to = { x: at.across === 'middle' ? at.x : at.x + (at.across === 'start' ? -2 : 2), y: at.y }
  return stroke === undefined ? [] : [{ kind: 'path', path: `M${from.x} ${from.y}L${to.x} ${to.y}`, stroke }]
}
