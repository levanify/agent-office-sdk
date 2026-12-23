import { bubbleSizing } from './bubble-size.ts'
import type { Element } from '@office/ooxml'
import { attribute, child } from '@office/ooxml'
import { headKinds, withHeads, type Head, type HeadSize } from '../layout/arrow-heads.ts'
import type { Instruction, Stroke } from '../model/drawing.ts'
import type { Dots, Group, Line, Plot } from './chart-spec.ts'
import { dotAt, isError, numberAt, stackOf, type Blanks } from './chart-scales.ts'
import { marksPoints } from './chart.ts'
import { upDownBars, type Move } from './up-down-bars.ts'
import { extentOf } from './scale.ts'
import type { Asked } from './draw-data-labels.ts'
import type { Drawn, Mark } from './draw-bars.ts'
import { solidPaint, strokeOf, flatFill, type LookPainter } from './paint-looks.ts'
import { at, type PlotSpace, type Side } from './plot-place.ts'
import { clipped } from './plot-space.ts'
import { hasLine, looksOf, symbolOf, symbolPath, symbolSize, circle, type SeriesLooks } from './point-looks.ts'
import { themeShade } from './theme-colours.ts'

interface Spot {
  readonly x: number
  readonly y: number
  readonly row: number
  readonly key: number
  readonly silent?: true
}
const beside = (p: Spot, far: number, place: string): Asked =>
  place === 't'
    ? { x: p.x, y: p.y - far, across: 'middle', down: 'end' }
    : place === 'b'
      ? { x: p.x, y: p.y + far, across: 'middle', down: 'start' }
      : place === 'l'
        ? { x: p.x - far - 2, y: p.y, across: 'end', down: 'middle' }
        : place === 'ctr'
          ? { x: p.x, y: p.y, across: 'middle', down: 'middle' }
          : { x: p.x + far + 2, y: p.y, across: 'start', down: 'middle' }
const line = (spots: readonly Spot[], smooth: boolean): string =>
  spots
    .map((p, i) => {
      if (i === 0) return `M${p.x} ${p.y}`
      const a = spots[i - 1] ?? p
      if (!smooth) return `L${p.x} ${p.y}`
      const before = spots[i - 2] ?? a,
        after = spots[i + 1] ?? p
      return `C${a.x + (p.x - before.x) / 6} ${a.y + (p.y - before.y) / 6} ${p.x - (after.x - a.x) / 6} ${p.y - (after.y - a.y) / 6} ${p.x} ${p.y}`
    })
    .join('')
export function symbolAt(
  marker: Element | undefined,
  symbol: string,
  p: { readonly x: number; readonly y: number },
  usual: ReturnType<SeriesLooks['point']>['usual'],
  looks: LookPainter,
): readonly Instruction[] {
  const size = symbolSize(marker),
    shape = symbolPath(symbol, p.x, p.y, size)
  if (shape === undefined) return []
  const look = child(marker, 'c:spPr'),
    stroke = strokeOf(look, looks.theme, { line: usual }),
    fill = shape.open ? undefined : flatFill(look, looks.theme, usual)
  return fill === undefined && stroke === undefined
    ? []
    : [
        {
          kind: 'path',
          path: shape.path,
          ...(fill === undefined ? {} : { fill: solidPaint(fill) }),
          ...(stroke === undefined ? {} : { stroke }),
        },
      ]
}
const headIn = (pen: Element | undefined, end: 'a:headEnd' | 'a:tailEnd'): Head | undefined => {
  const e = child(pen, end),
    size = (name: string): HeadSize => {
      const said = attribute(e, name)
      return said === 'sm' || said === 'lg' ? said : 'med'
    },
    kind = headKinds.find((k) => k === attribute(e, 'type'))
  return kind === undefined ? undefined : { kind, width: size('w'), length: size('len') }
}
function pointed(path: string, stroke: Stroke, pen: Element | undefined): readonly Instruction[] {
  const drawn = withHeads(path, stroke.width, headIn(pen, 'a:headEnd'), headIn(pen, 'a:tailEnd')),
    thin = { colour: stroke.colour, width: stroke.width }
  return [
    { kind: 'path', path: drawn.path, stroke },
    ...drawn.heads.map((h): Instruction =>
      h.filled
        ? { kind: 'path', path: h.path, fill: { kind: 'solid', colour: stroke.colour } }
        : { kind: 'path', path: h.path, stroke: thin },
    ),
  ]
}
interface Wanted {
  readonly series: Line | Dots
  readonly spots: readonly (Spot | undefined)[]
  readonly lined: boolean
  readonly marked: boolean
  readonly varied: boolean
  readonly width: number
}
function drawSeries(
  { series: s, spots, lined, marked, varied, width }: Wanted,
  looks: LookPainter,
  plot: PlotSpace,
): Drawn {
  const painted = looksOf(s, varied, looks.theme),
    strokes: Instruction[] = [],
    symbols: Instruction[] = [],
    marks: Mark[] = [],
    inside = inFrame(plot),
    pieces: Spot[][] = [[]],
    styled = new Set(s.points.filter((p) => p.parts.some((e) => e.name === 'c:spPr')).map((p) => p.key))
  for (const spot of spots) {
    if (spot === undefined) pieces.push([])
    else pieces.at(-1)?.push(spot)
  }
  if (lined)
    for (const piece of pieces) {
      const stroke = strokeOf(s.look, looks.theme, { line: painted.usual, width })
      if (piece.length < 2) continue
      if (styled.size === 0 || s.smooth) {
        if (stroke !== undefined)
          strokes.push({
            kind: 'path',
            path: line(piece, s.smooth),
            stroke: { cap: 'round', join: 'round', ...stroke },
          })
        continue
      }
      for (const [i, p] of piece.entries()) {
        const a = piece[i - 1],
          { look } = painted.point(p.key, p.row),
          own = strokeOf(look, looks.theme, { line: painted.usual, width })
        if (a !== undefined && own !== undefined)
          strokes.push(...pointed(line([a, p], false), own, child(look, 'a:ln')))
      }
    }
  for (const p of pieces.flat()) {
    const point = painted.point(p.key, p.row),
      symbol = symbolOf(point.marker, s.number, marked)
    if (!inside(p)) continue
    symbols.push(...symbolAt(point.marker, symbol, p, point.usual, looks))
    if (p.silent !== true)
      marks.push({
        region: { x: p.x, y: p.y, radius: symbol === 'none' ? 4 : Math.max(4, symbolSize(point.marker) / 2) },
        series: s.number,
        row: p.row,
        usual: 'r',
        place: (place) => beside(p, symbol === 'none' ? 3 : symbolSize(point.marker) / 2 + 2, place),
      })
  }
  return { instructions: [...clipped(plot.frame, strokes), ...symbols], marks }
}
const together = (all: readonly Drawn[]): Drawn => ({
  instructions: all.flatMap((d) => d.instructions),
  marks: all.flatMap((d) => d.marks),
})
const inFrame =
  ({ frame }: PlotSpace) =>
  (p: Spot): boolean =>
    p.x >= frame.x - 1 && p.x <= frame.x + frame.width + 1 && p.y >= frame.y - 1 && p.y <= frame.y + frame.height + 1

function movesIn(
  { series }: Group,
  lines: ReadonlyMap<number, readonly (Spot | undefined)[]>,
  stacks: ReturnType<typeof stackOf>,
): readonly Move[] {
  const last = series.at(-1)?.number ?? series[0].number,
    ends = new Map((lines.get(last) ?? []).flatMap((spot) => (spot === undefined ? [] : [[spot.row, spot] as const]))),
    height = (number: number, row: number): number => {
      const part = stacks.get(number)?.[row]
      return typeof part === 'object' ? part.to : 0
    }
  return (lines.get(series[0].number) ?? []).flatMap((start) => {
    const end = start === undefined ? undefined : ends.get(start.row)
    return start === undefined || end === undefined
      ? []
      : [
          {
            x: start.x,
            from: start.y,
            to: end.y,
            falls: height(last, start.row) < height(series[0].number, start.row),
          },
        ]
  })
}
export function drawLines(
  group: Group,
  keys: readonly number[],
  plot: PlotSpace,
  side: Side,
  looks: LookPainter,
  blanks: Blanks,
): Drawn {
  const { categories, scale } = side,
    stacks = stackOf(group, keys.length, blanks)
  if (categories === undefined) return { instructions: [], marks: [] }
  const lines = new Map(
      group.series.map((s) => [
        s.number,
        categories.order.flatMap((row): readonly (Spot | undefined)[] => {
          const part = stacks.get(s.number)?.[row] ?? 'gap'
          return part === 'joined'
            ? []
            : part === 'gap' || (scale.log && part.to <= 0)
              ? [undefined]
              : [
                  {
                    ...at(plot, categories.centre(row), scale.place(part.to)),
                    row,
                    key: keys[row] ?? row,
                    ...(isError(s.values, row, blanks) ? { silent: true } : {}),
                  },
                ]
        }),
      ]),
    ),
    tx = themeShade('tx1', looks.theme),
    extra: Instruction[] = []
  for (const e of group.kept.filter((k) => k.name === 'c:hiLowLines' || k.name === 'c:dropLines')) {
    const stroke = strokeOf(child(e, 'c:spPr'), looks.theme, { line: tx })
    const ends = new Map<number, Spot[]>()
    for (const spot of [...lines.values()].flat())
      if (spot !== undefined) {
        const there = ends.get(spot.row)
        if (there === undefined) ends.set(spot.row, [spot])
        else there.push(spot)
      }
    for (const spots of ends.values()) {
      const reach = extentOf([
          ...spots.map((p) => p.y),
          ...(e.name === 'c:dropLines' ? [at(plot, 0, side.x.stands).y] : []),
        ]),
        [first] = spots
      if (first !== undefined && reach !== undefined && stroke !== undefined)
        extra.push({ kind: 'path', path: `M${first.x} ${reach.least}V${reach.most}`, stroke })
    }
  }
  const bars = group.kept.find((e) => e.name === 'c:upDownBars')
  if (bars !== undefined)
    extra.push(...upDownBars(bars, movesIn(group, lines, stacks), categories.slot * plot.frame.width, looks))
  const marked = marksPoints(group),
    drawn = together(
      group.series.map((s) =>
        drawSeries(
          {
            series: s,
            spots: lines.get(s.number) ?? [],
            lined: hasLine(s.look, true),
            marked,
            varied: group.varied && group.series.length === 1,
            width: 2.25,
          },
          looks,
          plot,
        ),
      ),
    )
  return { instructions: [...clipped(plot.frame, extra), ...drawn.instructions], marks: drawn.marks }
}
export function drawAreas(group: Group, plot: PlotSpace, side: Side, looks: LookPainter, blanks: Blanks): Drawn {
  const { categories, scale } = side,
    instructions: Instruction[] = [],
    marks: Mark[] = []
  if (categories === undefined) return { instructions, marks }
  const stacks = stackOf(group, categories.count, blanks),
    stacked = group.stack !== 'none',
    shows = (v: number): boolean => v >= scale.least && v <= scale.most
  for (const s of stacked ? group.series.toReversed() : group.series) {
    const list = stacks.get(s.number) ?? [],
      runs: Edge[][] = [[]],
      { usual } = looksOf(s, false, looks.theme)
    for (const row of categories.order) {
      const part = list[row] ?? 'gap',
        along = categories.centre(row)
      if (typeof part === 'string' || (scale.log && part.to <= 0)) {
        runs.push([])
        continue
      }
      const top = at(plot, along, scale.place(part.to)),
        bottom = at(plot, along, stacked ? scale.place(part.from) : side.x.stands)
      runs.at(-1)?.push({ top, bottom })
      if (
        !(stacked && blanks.area === 'interpolate' && numberAt(s.values, row) === undefined) &&
        !isError(s.values, row, blanks) &&
        along >= 0 &&
        along <= 1 &&
        (shows(part.to) || (stacked && shows(part.from)))
      )
        marks.push({
          region: { x: top.x, y: top.y, radius: 4 },
          series: s.number,
          row,
          usual: 'ctr',
          place: () => ({ x: top.x, y: middleInside(top.y, bottom.y, plot), across: 'middle', down: 'middle' }),
        })
    }
    for (const run of runs)
      if (run.length > 0) instructions.push(...looks.shape(outline(run), plot.frame, s.look, { fill: usual }))
  }
  return { instructions, marks }
}
interface Edge {
  readonly top: { readonly x: number; readonly y: number }
  readonly bottom: { readonly x: number; readonly y: number }
}
const sliver = 1
const outline = (run: readonly Edge[]): string => {
  const [only] = run,
    wide =
      only !== undefined && run.length === 1
        ? [-sliver, sliver].map((by) => ({
            top: { ...only.top, x: only.top.x + by },
            bottom: { ...only.bottom, x: only.bottom.x + by },
          }))
        : run
  return `${[...wide.map((e) => e.top), ...wide.toReversed().map((e) => e.bottom)].map((p, i) => `${i === 0 ? 'M' : 'L'}${p.x} ${p.y}`).join('')}Z`
}
const middleInside = (a: number, b: number, { frame }: PlotSpace): number => {
  const held = (y: number): number => Math.min(frame.y + frame.height, Math.max(frame.y, y))
  return (held(a) + held(b)) / 2
}
export function drawDots(
  group: Extract<Plot, { readonly kind: 'dots' }>,
  plot: PlotSpace,
  side: Side,
  looks: LookPainter,
  blanks: Blanks,
): Drawn {
  const { series, sized, style, varied } = group,
    { bubbleSize, bubbleScale } = bubbleSizing(group)
  const { across, scale } = side,
    isVaried = varied && series.length === 1
  if (across === undefined || (sized && bubbleScale === 0)) return { instructions: [], marks: [] }
  const most = extentOf(series.flatMap((s) => (s.size?.values ?? []).filter((v) => typeof v === 'number')))?.most ?? 0,
    widest = (Math.min(plot.frame.width, plot.frame.height) * 0.25 * bubbleScale) / 100
  return together(
    series.map((s) => {
      const spots = s.keys.flatMap((key, row): readonly (Spot | undefined)[] => {
        const dot = dotAt(s, row, blanks)
        return dot === 'joined'
          ? []
          : dot === 'gap' || (across.log && dot.x <= 0) || (scale.log && dot.y <= 0)
            ? [undefined]
            : [{ ...at(plot, across.place(dot.x), scale.place(dot.y)), row, key }]
      })
      if (!sized)
        return drawSeries(
          {
            series: s,
            spots,
            lined: hasLine(s.look, style !== 'lineMarker' || s.look !== undefined),
            marked: true,
            varied: isVaried,
            width: 2.25,
          },
          looks,
          plot,
        )
      const painted = looksOf(s, isVaried, looks.theme),
        instructions: Instruction[] = [],
        marks: Mark[] = []
      for (const p of spots) {
        const size = p === undefined ? undefined : numberAt(s.size, p.row)
        if (p === undefined || size === undefined || size <= 0 || !inFrame(plot)(p)) continue
        const r = ((bubbleSize === 'diameter' ? size / most : Math.sqrt(size / most)) * widest) / 2,
          { look, usual } = painted.point(p.key, p.row)
        instructions.push(
          ...looks.shape(circle(p.x, p.y, r), { x: p.x - r, y: p.y - r, width: 2 * r, height: 2 * r }, look, {
            fill: usual,
          }),
        )
        marks.push({
          region: { x: p.x, y: p.y, radius: r },
          series: s.number,
          row: p.row,
          usual: 'r',
          place: (place) => beside(p, r, place),
        })
      }
      return { instructions, marks }
    }),
  )
}
