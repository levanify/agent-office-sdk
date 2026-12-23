import type { Frame, Instruction } from '../model/drawing.ts'
import { cosine, sine } from '../layout/turning.ts'
import { isPercent, stackOf, valueExtent, isError, type Blanks } from './chart-scales.ts'
import type { ChartSpec, Group, Line, Plot } from './chart-spec.ts'
import { marksPoints } from './chart.ts'
import type { ChartWords, Side, Written } from './chart-words.ts'
import type { Drawn, Mark } from './draw-bars.ts'
import type { Asked } from './draw-data-labels.ts'
import { symbolAt } from './draw-lines.ts'
import { formatOf, labelTextsOf, shown } from './formats-of-values.ts'
import { strokeOf, type LookPainter } from './paint-looks.ts'
import { hasLine, looksOf, symbolOf, symbolSize } from './point-looks.ts'
import { numberScale, type Scale } from './scale.ts'
import { themeShade } from './theme-colours.ts'

type AxesPlot = Extract<Plot, { readonly kind: 'axes' }>
interface Spot {
  readonly x: number
  readonly y: number
  readonly row: number
  readonly key: number
}
interface Spoke {
  readonly across: number
  readonly down: number
}
interface Web {
  readonly x: number
  readonly y: number
  readonly radius: number
  readonly spokes: readonly Spoke[]
}
const gapToLabels = 6,
  straight = 0.01,
  narrowest = 4
const spokesOf = (count: number): readonly Spoke[] =>
  Array.from({ length: count }, (_, i) => ({
    across: sine((i * 360) / Math.max(1, count)),
    down: -cosine((i * 360) / Math.max(1, count)),
  }))
const sideOf = (share: number): Side => (Math.abs(share) < straight ? 'middle' : share > 0 ? 'start' : 'end')
const at = ({ x, y, radius, spokes }: Web, row: number, share: number, beyond = 0): Pick<Spot, 'x' | 'y'> => {
  const { across = 0, down = -1 } = spokes[row] ?? {},
    far = radius * share + beyond
  return { x: x + across * far, y: y + down * far }
}
const outside = (web: Web, row: number, share: number, beyond: number): Asked => ({
  ...at(web, row, share, beyond),
  across: sideOf(web.spokes[row]?.across ?? 0),
  down: sideOf(web.spokes[row]?.down ?? 0),
})
function webIn(area: Frame, names: readonly Written[]): Web {
  const spokes = spokesOf(names.length),
    room = spokes.flatMap(({ across, down }, i) => {
      const { width = 0, height = 0 } = names[i] ?? {},
        beside = Math.abs(across) < straight ? [] : [(area.width / 2 - width) / Math.abs(across)],
        above = Math.abs(down) < straight ? [] : [(area.height / 2 - height) / Math.abs(down)]
      return [...beside, ...above]
    }),
    most = Math.min(area.width, area.height) / 2
  return {
    x: area.x + area.width / 2,
    y: area.y + area.height / 2,
    radius: Math.max(narrowest, Math.min(most, ...room.map((r) => r - gapToLabels))),
    spokes,
  }
}
const path = (spots: readonly Pick<Spot, 'x' | 'y'>[], closed: boolean): string =>
  `${spots.map((p, i) => `${i === 0 ? 'M' : 'L'}${p.x} ${p.y}`).join('')}${closed ? 'Z' : ''}`
const drawnPath = (line: string, stroke: ReturnType<typeof strokeOf>): readonly Instruction[] =>
  stroke === undefined || line === '' ? [] : [{ kind: 'path', path: line, stroke }]

function drawWeb(
  spec: ChartSpec,
  plot: AxesPlot,
  web: Web,
  scale: Scale,
  names: readonly Written[],
  words: ChartWords,
  looks: LookPainter,
): { readonly under: readonly Instruction[]; readonly over: readonly Instruction[] } {
  const { x, y } = plot.first,
    ink = themeShade('tx1', looks.theme),
    usual = { line: { ...ink, opacity: 0.15 } },
    rows = web.spokes.map((_, row) => row),
    ring = (share: number): string =>
      path(
        rows.map((row) => at(web, row, share)),
        true,
      ),
    spokes = rows.map((row) => path([web, at(web, row, 1)], false)).join(''),
    rings = (values: readonly number[]): string =>
      values
        .map(scale.place)
        .filter((share) => share > 0 && share <= 1 + 1e-9)
        .map(ring)
        .join('')
  const under = [
    ...(y.minorGrid === undefined ? [] : drawnPath(rings(scale.minor), strokeOf(y.minorGrid.look, looks.theme, usual))),
    ...(y.grid === undefined ? [] : drawnPath(rings(scale.ticks), strokeOf(y.grid.look, looks.theme, usual))),
    ...(x.grid === undefined ? [] : drawnPath(spokes, strokeOf(x.grid.look, looks.theme, usual))),
    ...(y.hidden ? [] : drawnPath(spokes, strokeOf(y.look, looks.theme, { line: { ...ink, opacity: 0.5 } }))),
  ]
  if (y.hidden || y.labels === 'none')
    return { under, over: names.flatMap((name, row) => around(web, row, name, words)) }
  const style = words.style(y.words),
    code = isPercent(plot, 'first') ? '0%' : formatOf(y.format, plot.groups[0].series[0].values.format),
    numbers = scale.ticks.flatMap((value) => {
      const share = scale.place(value),
        written = words.write(shown(value / (y.unit?.size ?? 1), code, spec.from1904), style)
      return share < -1e-9 || share > 1 + 1e-9
        ? []
        : words.put(written, web.x - gapToLabels / 2, web.y - share * web.radius, 'end', 'middle')
    })
  return { under, over: [...numbers, ...names.flatMap((name, row) => around(web, row, name, words))] }
}
function around(web: Web, row: number, name: Written, words: ChartWords): readonly Instruction[] {
  const { x, y, across, down } = outside(web, row, 1, gapToLabels)
  return words.put(name, x, y, across, down)
}
function piecesOf(spots: readonly (Spot | undefined)[]): readonly (readonly Spot[])[] {
  const gap = spots.indexOf(undefined),
    turned = [...spots.slice(gap + 1), ...spots.slice(0, gap + 1)],
    pieces: Spot[][] = [[]]
  for (const spot of turned) {
    if (spot === undefined) pieces.push([])
    else pieces.at(-1)?.push(spot)
  }
  return pieces.filter((piece) => piece.length > 0)
}
function outlineOf(
  series: Line,
  spots: readonly (Spot | undefined)[],
  varied: boolean,
  looks: LookPainter,
): readonly Instruction[] {
  if (!hasLine(series.look, true)) return []
  const { usual, point } = looksOf(series, varied, looks.theme),
    pen = { line: usual, width: 2.25 },
    whole = !spots.includes(undefined),
    own = new Set(series.points.filter((p) => p.parts.some((e) => e.name === 'c:spPr')).map((p) => p.key)),
    round = { cap: 'round', join: 'round' } as const
  return piecesOf(spots).flatMap((piece) => {
    if (piece.length < 2) return []
    if (own.size === 0) {
      const stroke = strokeOf(series.look, looks.theme, pen)
      return stroke === undefined ? [] : drawnPath(path(piece, whole), { ...round, ...stroke })
    }
    return piece.flatMap((p, i) => {
      const before = piece[i - 1] ?? (whole ? piece.at(-1) : undefined),
        stroke = strokeOf(point(p.key, p.row).look, looks.theme, pen)
      return before === undefined || stroke === undefined
        ? []
        : drawnPath(path([before, p], false), { ...round, ...stroke })
    })
  })
}
function drawGroup(
  group: Group,
  keys: readonly number[],
  web: Web,
  scale: Scale,
  looks: LookPainter,
  blanks: Blanks,
  area: Frame,
): Drawn {
  const stacks = stackOf(group, keys.length, blanks),
    instructions: Instruction[] = [],
    marks: Mark[] = [],
    filled = group.kind === 'filled_radar',
    marked = marksPoints(group),
    varied = group.varied && group.series.length === 1
  for (const series of group.series) {
    const spots = keys.flatMap((key, row): readonly (Spot | undefined)[] => {
        const part = stacks.get(series.number)?.[row] ?? 'gap'
        if (part === 'joined') return []
        if (part === 'gap' || (scale.log && part.to <= 0)) return [undefined]
        return [{ ...at(web, row, Math.min(1, Math.max(0, scale.place(part.to)))), row, key }]
      }),
      present = spots.filter((spot) => spot !== undefined),
      painted = looksOf(series, varied, looks.theme)
    if (filled) instructions.push(...looks.shape(path(present, true), area, series.look, { fill: painted.usual }))
    else instructions.push(...outlineOf(series, spots, varied, looks))
    for (const spot of present) {
      const { marker, usual } = painted.point(spot.key, spot.row),
        symbol = filled ? 'none' : symbolOf(marker, series.number, marked),
        reach = symbol === 'none' ? 3 : symbolSize(marker) / 2 + 2
      if (!filled) instructions.push(...symbolAt(marker, symbol, spot, usual, looks))
      if (isError(series.values, spot.row, blanks)) continue
      const spoke = { ...web, x: spot.x, y: spot.y }
      marks.push({
        series: series.number,
        row: spot.row,
        region: { x: spot.x, y: spot.y, radius: Math.max(4, reach) },
        usual: 'outEnd',
        place: () => outside(spoke, spot.row, 0, reach),
      })
    }
  }
  return { instructions, marks }
}

export interface RadarParts {
  readonly drawn: Drawn
  readonly instructions: readonly Instruction[]
}
export function drawRadar(
  spec: ChartSpec,
  plot: AxesPlot,
  area: Frame,
  inner: boolean,
  words: ChartWords,
  looks: LookPainter,
  blanks: Blanks,
): RadarParts {
  const { x, y } = plot.first,
    [group] = plot.groups,
    { keys, labels } = plot.rows,
    named = !x.hidden && x.labels !== 'none',
    style = words.style(x.words),
    names = keys.map((_, row) => {
      const text = named ? labelTextsOf(labels, row, spec.from1904) : ''
      return words.write(text === '' && named ? String(row + 1) : text, style, area.width / 4)
    }),
    web = webIn(area, inner ? names.map((name) => ({ ...name, width: -gapToLabels, height: -gapToLabels })) : names),
    line = words.write('Ag', words.style(y.words)).height,
    percent = isPercent(plot, 'first'),
    extent = valueExtent(plot, 'first', y.log !== undefined, blanks),
    scale = numberScale(y, { extent, percent, apart: false }, () => Math.max(1, web.radius / (line * 1.2))),
    { under, over } = drawWeb(spec, plot, web, scale, named ? names : [], words, looks),
    drawn = drawGroup(group, keys, web, scale, looks, blanks, area),
    backdrop = looks.shape(
      path(
        web.spokes.map((_, row) => at(web, row, 1)),
        true,
      ),
      area,
      spec.plotLook,
      {},
    )
  return { drawn, instructions: [...backdrop, ...under, ...drawn.instructions, ...over] }
}
