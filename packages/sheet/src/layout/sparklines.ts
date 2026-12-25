import { rectangle, type Frame, type Instruction } from '@office/draw'
import { loadFormula, referencesIn } from '../calculator/formula-text.ts'
import { boxIn } from '../model/boxes.ts'
import { shownValue } from '../model/cell.ts'
import type { Sparkline } from '../model/sheet-parts.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import type { CellLooks } from './cell-looks.ts'
import { largest, smallest } from '../model/extremes.ts'

const most = 5000
function valuesOf(line: Sparkline, book: WorkbookReader, sheet: SheetReader): readonly (number | undefined)[] {
  const found: (number | undefined)[] = []
  for (const reference of referencesIn(loadFormula(line.source))) {
    const on = reference.sheet === undefined ? sheet : book.sheet(reference.sheet),
      box = on === undefined ? undefined : boxIn(on, reference.area)
    if (on === undefined || box === undefined) continue
    for (let row = box.fromRow; row <= box.toRow && found.length < most; row++)
      for (let column = box.fromColumn; column <= box.toColumn && found.length < most; column++) {
        const r = on.rows.keyAt(row),
          c = on.columns.keyAt(column)
        if (
          r === undefined ||
          c === undefined ||
          on.rowSizes.get(r)?.hidden === true ||
          on.columnSizes.get(c)?.hidden === true
        )
          continue
        const value = shownValue(on.cell(r, c))
        found.push(
          typeof value === 'number'
            ? value
            : value === null || value === ''
              ? line.empty === 'zero'
                ? 0
                : undefined
              : 0,
        )
      }
  }
  return found
}
function marksOn(
  values: readonly (number | undefined)[],
  { points, backwards }: Sparkline,
  looks: CellLooks,
): ReadonlyMap<number, string> {
  const marks = new Map<number, string>()
  if (points === undefined) return marks
  const there = values.flatMap((v, i) => (v === undefined ? [] : [{ v, i }])),
    seen = there.map(({ v }) => v),
    top = largest(seen, Number.NEGATIVE_INFINITY),
    low = smallest(seen, Number.POSITIVE_INFINITY),
    [start, end] = backwards === true ? [there.at(-1), there[0]] : [there[0], there.at(-1)]
  const mark = (colour: Sparkline['colour'], on: readonly { readonly i: number }[]): void => {
    const ink = looks.colour(colour)
    if (ink !== undefined) for (const { i } of on) marks.set(i, ink)
  }
  mark(points.first, start === undefined ? [] : [start])
  mark(points.last, end === undefined ? [] : [end])
  mark(
    points.highest,
    there.filter(({ v }) => v === top),
  )
  mark(
    points.lowest,
    there.filter(({ v }) => v === low),
  )
  return marks
}
export function drawSparklines(
  book: WorkbookReader,
  sheet: SheetReader,
  looks: CellLooks,
): (line: Sparkline, frame: Frame) => readonly Instruction[] {
  const scales = new Map<string, { readonly least: number; readonly most: number }>()
  return (line, frame) => {
    const inOrder = valuesOf(line, book, sheet),
      values = line.backwards === true ? inOrder.toReversed() : inOrder,
      numbers = values.filter((v) => v !== undefined),
      colour = looks.colour(line.colour) ?? '#376092',
      negative = looks.colour(line.negative) ?? (line.kind === 'line' ? colour : '#D00000')
    if (numbers.length === 0) return []
    const x = frame.x + 2.25,
      y = frame.y + 2.25,
      width = frame.width - 5.25,
      height = frame.height - 5.25
    if (width <= 0 || height <= 0) return []
    let leastSeen = smallest(numbers, Number.POSITIVE_INFINITY),
      mostSeen = largest(numbers, Number.NEGATIVE_INFINITY)
    if (line.group !== undefined && line.kind !== 'stacked' && !scales.has(line.group)) {
      for (const other of sheet.parts.sparklines) {
        if (other === line || other.group !== line.group) continue
        for (const value of valuesOf(other, book, sheet))
          if (value !== undefined) {
            leastSeen = Math.min(leastSeen, value)
            mostSeen = Math.max(mostSeen, value)
          }
      }
      scales.set(line.group, { least: leastSeen, most: mostSeen })
    }
    const own = (line.group === undefined ? undefined : scales.get(line.group)) ?? { least: leastSeen, most: mostSeen }
    const least = line.least ?? (line.kind === 'line' ? own.least : Math.min(0, own.least)),
      top = line.most ?? (line.kind === 'line' ? own.most : Math.max(0, own.most)),
      span = top - least
    const up = (value: number): number =>
        y + height - (span <= 0 ? 0.5 : (Math.min(top, Math.max(least, value)) - least) / span) * height,
      out: Instruction[] = []
    if (line.axis && least <= 0 && top >= 0)
      out.push({
        kind: 'path',
        path: `M${x} ${line.kind === 'stacked' ? y + height / 2 : up(0)}H${x + width}`,
        stroke: { colour: '#000000', width: 0.5 },
      })
    const marks = marksOn(values, line, looks)
    if (line.kind === 'line') {
      const step = values.length < 2 ? 0 : width / (values.length - 1),
        at = (i: number): number => (values.length < 2 ? x + width / 2 : x + i * step)
      let path = '',
        drawing = false
      values.forEach((v, i) => {
        if (v === undefined) {
          if (line.empty !== 'span') drawing = false
          return
        }
        path += `${drawing ? 'L' : 'M'}${at(i)} ${up(v)}`
        drawing = true
      })
      out.push({ kind: 'path', path, stroke: { colour, width: line.width ?? 0.75, join: 'round', cap: 'round' } })
      values.forEach((v, i) => {
        const dot =
            marks.get(i) ??
            (line.markers || numbers.length === 1 || (line.negative !== undefined && v !== undefined && v < 0)
              ? v !== undefined && v < 0
                ? negative
                : colour
              : undefined),
          half = Math.max(1.1, (line.width ?? 0) * 0.9)
        if (v !== undefined && dot !== undefined)
          out.push({
            kind: 'path',
            path: rectangle(at(i) - half, up(v) - half, half * 2, half * 2),
            fill: { kind: 'solid', colour: dot },
          })
      })
      return out
    }
    const step = width / values.length,
      gap = Math.min(step * 0.25, 1.5),
      bars = { over: '', under: '' },
      zero = span <= 0 ? y + height : up(Math.max(least, Math.min(top, 0)))
    values.forEach((v, i) => {
      if (v === undefined || v === 0) return
      const left = x + i * step + gap / 2,
        wide = Math.max(0.3, step - gap),
        edge = line.kind === 'stacked' ? (v > 0 ? y : y + height) : span <= 0 ? y : up(v),
        from = line.kind === 'stacked' ? y + height / 2 : zero,
        bar = rectangle(left, Math.min(edge, from), wide, Math.max(0.5, Math.abs(edge - from)))
      const own = marks.get(i)
      if (own !== undefined) out.push({ kind: 'path', path: bar, fill: { kind: 'solid', colour: own } })
      else if (v < 0) bars.under += bar
      else bars.over += bar
    })
    if (bars.over !== '') out.push({ kind: 'path', path: bars.over, fill: { kind: 'solid', colour } })
    if (bars.under !== '') out.push({ kind: 'path', path: bars.under, fill: { kind: 'solid', colour: negative } })
    return out
  }
}
