import type { Frame, Instruction } from '../model/drawing.ts'
import { rectangle } from '../text/draw-line.ts'
import { isOn, valueOf } from './assembled.ts'
import { marksPoints, ruleOf } from './chart.ts'
import type { ChartSpec, Dots, Legend, Line, Plot } from './chart-spec.ts'
import { groupLooks } from './block-marks.ts'
import { branchesIn, pathsOf, varyingIn } from './block-tree.ts'
import type { ChartWords, Written } from './chart-words.ts'
import { nameOf, shownSeries } from './find-in-chart.ts'
import { labelTextsOf } from './formats-of-values.ts'
import { symbolAt } from './draw-lines.ts'
import { strokeOf, type LookPainter } from './paint-looks.ts'
import { manual } from './plot-space.ts'
import { hasLine, looksOf, symbolOf } from './point-looks.ts'

interface Entry {
  readonly written: Written
  readonly key: (frame: Frame) => readonly Instruction[]
  readonly lined: boolean
}
export interface ReadyLegend {
  readonly width: number
  readonly height: number
  readonly draw: (x: number, y: number) => readonly Instruction[]
}
const keyWidth = 8,
  lineWidth = 22,
  gap = 5
const groupOf = (plot: Plot, s: Line | Dots) =>
  plot.kind === 'axes' ? plot.groups.find((g) => g.series.some((x) => x.number === s.number)) : undefined
export function keyFor(
  spec: ChartSpec,
  s: Line | Dots,
  looks: LookPainter,
  row?: number,
  painted = looksOf(s, varyingIn(spec.plot), looks.theme),
): Pick<Entry, 'key' | 'lined'> {
  const { plot } = spec,
    group = groupOf(plot, s),
    stroked = group !== undefined && ruleOf(group).stroked,
    lined = stroked || (plot.kind === 'dots' && !plot.sized && hasLine(s.look, true)),
    keys = 'keys' in s ? s.keys : plot.kind === 'dots' ? [] : plot.rows.keys
  const point =
      row === undefined
        ? { look: s.look, usual: painted.usual, marker: s.marker }
        : painted.point(keys[row] ?? row, row),
    dotted = stroked || (plot.kind === 'dots' && !plot.sized),
    marked = group === undefined ? true : marksPoints(group)
  return {
    lined,
    key: (frame) => {
      const y = frame.y + frame.height / 2,
        middle = { x: frame.x + frame.width / 2, y },
        stroke = lined ? strokeOf(point.look, looks.theme, { line: point.usual, width: 2.25 }) : undefined
      if (dotted)
        return [
          ...(stroke === undefined
            ? []
            : [{ kind: 'path', path: `M${frame.x} ${y}H${frame.x + frame.width}`, stroke } as const]),
          ...symbolAt(point.marker, symbolOf(point.marker, s.number, marked), middle, point.usual, looks),
        ]
      const box = { x: middle.x - 3.5, y: y - 3.5, width: 7, height: 7 }
      return looks.shape(rectangle(box.x, box.y, box.width, box.height), box, point.look, { fill: point.usual })
    },
  }
}
export const deletedEntries = (legend: Legend | undefined): ReadonlySet<number> =>
  new Set(
    (legend?.kept ?? [])
      .filter((e) => e.name === 'c:legendEntry' && isOn(e, 'c:delete') === true)
      .map((e) => Number(valueOf(e, 'c:idx'))),
  )
function entriesOf(spec: ChartSpec, words: ChartWords, looks: LookPainter, width: number): readonly Entry[] {
  const { plot, legend } = spec,
    style = words.style(legend?.words),
    out = new Set(legend?.leftOut ?? []),
    gone = deletedEntries(legend),
    write = (text: string): Written => words.write(text, style, width, 'left')
  if (
    plot.kind === 'pie' ||
    plot.kind === 'rings' ||
    (plot.kind === 'axes' && plot.groups.length === 1 && plot.groups[0].varied && plot.groups[0].series.length === 1)
  ) {
    const [one] = shownSeries(spec),
      said = plot.rows.keys.map((_, row) => labelTextsOf(plot.rows.labels, row, spec.from1904))
    return one === undefined
      ? []
      : said.flatMap((text, row) =>
          gone.has(row)
            ? []
            : [{ ...keyFor(spec, one, looks, row), written: write(text === '' ? String(row + 1) : text) }],
        )
  }
  if (plot.kind === 'blocks' && plot.drawn !== 'funnel') {
    const { all, byRow } = branchesIn(plot),
      paths = pathsOf(plot.rows),
      ofRows = looksOf(plot.series[0], byRow, looks.theme),
      ofGroups = groupLooks(ofRows, plot.series[0])(0)
    return all.map(({ name, firstRow }) => ({
      ...keyFor(spec, plot.series[0], looks, firstRow, (paths[firstRow]?.length ?? 1) > 1 ? ofGroups : ofRows),
      written: write(name),
    }))
  }
  const listed = shownSeries(spec),
    side = legend?.side === 'right' || legend?.side === 'left' || legend?.side === 'corner',
    [first] = plot.kind === 'axes' ? plot.groups : [],
    turned =
      side &&
      plot.kind === 'axes' &&
      plot.groups.length === 1 &&
      first !== undefined &&
      first.stack !== 'none' &&
      ruleOf(first).element === 'c:barChart' &&
      first.kind === 'column'
  const all = listed
    .map((s, i) => [s, i] as const)
    .filter(([s]) => !out.has(s.number))
    .map(([s, i]) => ({ ...keyFor(spec, s, looks), written: write(nameOf(s, i)) }))
  return turned ? all.toReversed() : all
}
export function legendFor(
  spec: ChartSpec,
  whole: Frame,
  words: ChartWords,
  looks: LookPainter,
): ReadyLegend | undefined {
  const { legend } = spec
  if (legend === undefined) return undefined
  const side = legend.side === 'right' || legend.side === 'left' || legend.side === 'corner',
    entries = entriesOf(spec, words, looks, side ? whole.width * 0.28 : whole.width * 0.6)
  if (entries.length === 0) return undefined
  const some = entries.some((e) => e.lined),
    key = (e: Entry): number => (e.lined || (side && some) ? lineWidth : keyWidth),
    given = { width: manual(legend.layout, 'c:w'), height: manual(legend.layout, 'c:h') },
    limit = given.width === undefined ? whole.width * (side ? 0.36 : 0.96) : given.width * whole.width,
    rows: Entry[][] = [],
    tall = Math.max(...entries.map((e) => e.written.height))
  if (side && (given.height === undefined || given.width === undefined || given.width < given.height * 1.5))
    for (const e of entries) rows.push([e])
  else {
    let used = Infinity
    for (const e of entries) {
      const wide = key(e) + gap + e.written.width + 12
      if (used + wide - 12 > limit) {
        rows.push([])
        used = 0
      }
      rows.at(-1)?.push(e)
      used += wide
    }
  }
  const widths = rows.map((row) => row.reduce((sum, e) => sum + key(e) + gap + e.written.width + 12, -12)),
    width = Math.max(...widths),
    heights = rows.map((row) => Math.max(...row.map((e) => e.written.height), tall) + 2),
    height = heights.reduce((sum, h) => sum + h, 0)
  return {
    width,
    height,
    draw: (left, top) => {
      const frame = { x: left - 3, y: top - 1, width: width + 6, height: height + 2 },
        out: Instruction[] = [
          ...(legend.look === undefined
            ? []
            : looks.shape(rectangle(frame.x, frame.y, frame.width, frame.height), frame, legend.look, {})),
        ]
      let y = top
      for (const [i, row] of rows.entries()) {
        const high = heights[i] ?? 0
        let x = side ? left : left + (width - (widths[i] ?? 0)) / 2
        for (const e of row) {
          out.push(
            ...e.key({ x, y, width: key(e), height: high }),
            ...words.put(e.written, x + key(e) + gap, y + high / 2, 'start', 'middle'),
          )
          x += key(e) + gap + e.written.width + 12
        }
        y += high
      }
      return out
    },
  }
}
