import { each } from '@office/core'
import { linesOf, seriesOf } from './chart.ts'
import type { ChartSpec, Data, Dots, Line, Plot } from './chart-spec.ts'
import { layoutOf, type TableSource } from './table-layout.ts'

export interface Corner {
  readonly sheet: string
  readonly column: number
  readonly row: number
  readonly lastColumn: number
  readonly lastRow: number
}
const columnNumber = (text: string): number =>
  Array.from(text.toUpperCase()).reduce((sum, c) => sum * 26 + c.charCodeAt(0) - 64, 0)
export function cellsIn(formula: string | undefined): Corner | undefined {
  const read =
    /^(?:'((?:[^']|'')+)'|([^'!]+))!\$?([A-Za-z]{1,3})\$?(\d{1,7})(?::\$?([A-Za-z]{1,3})\$?(\d{1,7}))?$/.exec(
      formula?.trim() ?? '',
    )
  if (read === null) return undefined
  const [, quoted, bare, a = '', row = '', b = a, last = row] = read
  return {
    sheet: quoted?.replaceAll("''", "'") ?? bare ?? '',
    column: columnNumber(a),
    row: Number(row),
    lastColumn: columnNumber(b),
    lastRow: Number(last),
  }
}
const unplaced = (data: Data): Data => ({ ...data, from: undefined })
const bareSeries = <S extends Line | Dots>(s: S): S => ({
  ...s,
  name: s.name === undefined ? undefined : { ...s.name, from: undefined },
  labels:
    s.labels?.cells === undefined ? s.labels : { ...s.labels, cells: { texts: s.labels.cells.texts, from: undefined } },
})
const bareLine = (s: Line): Line => ({ ...bareSeries(s), values: unplaced(s.values) })
const bareDots = (s: Dots): Dots => ({
  ...bareSeries(s),
  x: unplaced(s.x),
  y: unplaced(s.y),
  size: s.size === undefined ? undefined : unplaced(s.size),
})
export function withoutPlaces(plot: Plot): Plot {
  switch (plot.kind) {
    case 'dots':
      return { ...plot, series: each(plot.series, bareDots) }
    case 'axes':
      return {
        ...plot,
        rows: { ...plot.rows, labels: { ...plot.rows.labels, from: undefined } },
        groups: each(plot.groups, (g) => ({ ...g, series: each(g.series, bareLine) })),
      }
    case 'pie':
      return {
        ...plot,
        rows: { ...plot.rows, labels: { ...plot.rows.labels, from: undefined } },
        shown: bareLine(plot.shown),
        notShown: plot.notShown.map(bareLine),
      }
    case 'rings':
    case 'blocks':
      return {
        ...plot,
        rows: { ...plot.rows, labels: { ...plot.rows.labels, from: undefined } },
        series: each(plot.series, bareLine),
      }
  }
}
const placesOf = (s: Line | Dots): readonly (string | undefined)[] => [
  s.name?.from,
  s.labels?.cells?.from,
  ...('keys' in s ? [s.x.from, s.y.from, s.size?.from] : [s.values.from]),
]
const same = (a: string | undefined, b: string | undefined): boolean =>
  a === b ||
  (a !== undefined &&
    b !== undefined &&
    JSON.stringify(cellsIn(a)) === JSON.stringify(cellsIn(b)) &&
    cellsIn(a) !== undefined)

export function asTable(spec: ChartSpec): ChartSpec {
  const first = seriesOf(spec)[0],
    corner = cellsIn(
      spec.plot.kind === 'dots'
        ? first !== undefined && 'keys' in first
          ? first.x.from
          : undefined
        : (spec.plot.rows.labels.from ?? linesOf(spec)[0]?.values.from),
    )
  if (corner === undefined || corner.row < 2) return spec
  const column = spec.plot.kind !== 'dots' && spec.plot.rows.labels.kind === 'none' ? corner.column - 1 : corner.column
  const source: TableSource = { kind: 'table', sheet: corner.sheet, row: corner.row - 1, column },
    bare: ChartSpec = { ...spec, plot: withoutPlaces(spec.plot), source }
  if (column < 1 || linesOf(spec).some((s) => s.ownLabels !== undefined)) return spec
  const layout = layoutOf(bare, source),
    rows = spec.plot.kind === 'dots' ? undefined : spec.plot.rows
  const fits =
    same(layout.labels, rows?.labels.from) &&
    seriesOf(spec).every((s) => {
      const refs = layout.series.get(s.number)
      if (refs === undefined) return false
      const wanted = [
        s.name === undefined ? undefined : refs.name,
        s.labels?.cells === undefined ? undefined : refs.texts,
        ...('keys' in s ? [refs.x, refs.values, refs.size] : [refs.values]),
      ]
      return (
        placesOf(s).every((place, i) => same(place, wanted[i])) &&
        ('keys' in s
          ? s.x.values.length === s.keys.length && s.y.values.length === s.keys.length
          : s.values.values.length === rows?.keys.length)
      )
    })
  return fits ? bare : spec
}
