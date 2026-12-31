import type { Frame, Instruction } from '../model/drawing.ts'
import { rectangle } from '../text/draw-line.ts'
import type { Sector } from './chart-targets.ts'
import type { Group, Labels } from './chart-spec.ts'
import { barSpacing, isError, stackOf, type Blanks } from './chart-scales.ts'
import { labelPosition, type Asked } from './draw-data-labels.ts'
import type { LookPainter } from './paint-looks.ts'
import { strokeOf } from './paint-looks.ts'
import { at, type PlotSpace, type Side } from './plot-place.ts'
import { looksOf } from './point-looks.ts'
import { themeShade } from './theme-colours.ts'

export interface Mark {
  readonly region?:
    Frame | { readonly x: number; readonly y: number; readonly radius: number; readonly sector?: Sector }
  readonly series: number
  readonly row: number
  readonly place: (place: string) => Asked
  readonly usual: string
}
export interface Drawn {
  readonly instructions: readonly Instruction[]
  readonly marks: readonly Mark[]
}
function atBarEdge(labels: Labels | undefined, key: number): boolean {
  if (labels === undefined) return false
  const own = labels.points.find((point) => point.key === key)
  if (own?.gone === true) return false
  const position = labelPosition(labels, own, 'ctr')
  return position === 'inBase' || position === 'inEnd'
}

const space = 3,
  unseen = 1e-6,
  nothing = { from: 0, to: 0 } as const
export function barLabel({ x, y, width, height }: Frame, flat: boolean, forward: boolean, place: string): Asked {
  const middleX = x + width / 2,
    middleY = y + height / 2
  if (place === 'ctr') return { x: middleX, y: middleY, across: 'middle', down: 'middle' }
  const outside = place !== 'inEnd' && place !== 'inBase',
    end = place !== 'inBase'
  if (flat) {
    const right = forward === end
    return {
      x: right ? x + width + (outside ? space : -space) : x + (outside ? -space : space),
      y: middleY,
      across: right === outside ? 'start' : 'end',
      down: 'middle',
    }
  }
  const top = forward === end
  return {
    x: middleX,
    y: top ? y + (outside ? -1 : 1) : y + height + (outside ? 1 : -1),
    across: 'middle',
    down: top === outside ? 'end' : 'start',
  }
}
export function drawBars(
  group: Group,
  keys: readonly number[],
  plot: PlotSpace,
  side: Side,
  looks: LookPainter,
  blanks: Blanks,
): Drawn {
  const { categories, scale } = side,
    instructions: Instruction[] = [],
    marks: Mark[] = []
  if (categories === undefined) return { instructions, marks }
  const spacing = barSpacing(group),
    stacked = group.stack !== 'none',
    n = stacked ? 1 : group.series.length,
    overlap = stacked ? 0 : spacing.overlap / 100,
    gap = spacing.gap / 100,
    wide = categories.slot / (n - (n - 1) * overlap + gap),
    total = wide * (n - (n - 1) * overlap),
    stacks = stackOf(group, keys.length, blanks),
    only = group.series.length === 1
  const order = group.series.map((s, i) => [s, i] as const),
    held = (v: number): number => Math.min(scale.most, Math.max(scale.least, v)),
    shows = (v: number): boolean => v >= scale.least && v <= scale.most,
    flipped = side.x.axis.backwards ? -1 : 1
  const joins = group.kept.find((e) => e.name === 'c:serLines')
  for (const [s, i] of order) {
    const painted = looksOf(s, group.varied && only, looks.theme),
      inverted = s.kept.find((e) => e.name === 'c:invertIfNegative')?.attributes['val'] === '1'
    let before: { readonly along: number; readonly up: number } | undefined
    for (const [row, key] of keys.entries()) {
      const known = stacks.get(s.number)?.[row] ?? 'gap',
        centre = categories.centre(row),
        failed = known === 'gap' && !stacked && isError(s.values, row, blanks),
        bar = failed ? nothing : known
      if (typeof bar === 'string' || Number.isNaN(centre) || (scale.log && bar.to <= 0)) {
        before = undefined
        continue
      }
      const from = stacked || failed ? scale.place(held(bar.from)) : side.x.stands,
        to = scale.place(held(bar.to)),
        start = centre + flipped * (-total / 2 + (stacked ? 0 : i * wide * (1 - overlap))),
        a = at(plot, start, from),
        b = at(plot, start + flipped * wide, to)
      const frame = {
          x: Math.min(a.x, b.x),
          y: Math.min(a.y, b.y),
          width: Math.abs(a.x - b.x),
          height: Math.abs(a.y - b.y),
        },
        { look, usual } = painted.point(key, row),
        forward = to === from ? bar.to >= bar.from !== side.y.axis.backwards : to > from
      if (joins !== undefined && stacked && before !== undefined) {
        const p = at(plot, before.along, before.up),
          q = at(plot, start, to),
          stroke = strokeOf(
            joins.children.find((c) => typeof c !== 'string'),
            looks.theme,
            { line: themeShade('tx1', looks.theme) },
          )
        if (stroke !== undefined) instructions.push({ kind: 'path', path: `M${p.x} ${p.y}L${q.x} ${q.y}`, stroke })
      }
      before = { along: start + flipped * wide, up: to }
      if (frame.width > 0 && frame.height > 0)
        instructions.push(
          ...looks.shape(
            rectangle(frame.x, frame.y, frame.width, frame.height),
            frame,
            inverted && bar.to < bar.from ? undefined : look,
            inverted && bar.to < bar.from ? { fill: themeShade('bg1', looks.theme), line: usual } : { fill: usual },
          ),
        )
      const flatStack = stacked && plot.flat,
        { backwards } = side.y.axis,
        empty = to === from && bar.to === bar.from,
        lengthwise = !empty && (flatStack ? backwards : !forward),
        sideways = side.x.axis.backwards !== (flatStack && forward === backwards),
        mirrored = plot.flat ? { x: lengthwise, y: sideways } : { x: sideways, y: lengthwise }
      if (
        centre >= 0 &&
        centre <= 1 &&
        (Math.abs(to - from) > unseen || failed || shows(bar.to) || (stacked && atBarEdge(s.labels, key)))
      )
        marks.push({
          region: frame,
          series: s.number,
          row,
          usual: stacked ? 'ctr' : 'outEnd',
          place: (place) => {
            if (!stacked || (place !== 'inBase' && place !== 'inEnd'))
              return { ...barLabel(frame, plot.flat, forward, place), mirrored }
            const outside = !shows(bar.to) && from === to
            const point = !shows(bar.to) && place === 'inEnd' ? at(plot, centre, scale.place(bar.to)) : undefined
            const anchor = point === undefined ? frame : plot.flat ? { ...frame, x: point.x } : { ...frame, y: point.y }
            const reverse = outside && bar.to < scale.least
            return { ...barLabel(anchor, plot.flat, reverse ? !forward : forward, place), barEdge: true, mirrored }
          },
        })
    }
  }
  return { instructions, marks }
}
