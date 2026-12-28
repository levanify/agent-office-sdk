import { isDateFormat, readFormat } from '@office/draw'
import { isRefusal, refuse, type RawEdit, type Refusal } from '@office/core'
import type { Box } from '../model/address.ts'
import { boxIn, contains, span } from '../model/boxes.ts'
import type { Cell } from '../model/cell.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import type { Side } from './shift-cells.ts'
import { lastingScalar } from './lasting.ts'
import { BecameValues } from './became-values.ts'
import { refusingFormulas } from './new-formulas.ts'
import { LookList, shiftedContent, type Pasted, type Taken } from './paste.ts'
import { inheritedStyle } from '../model/inherited-style.ts'
import { seriesFrom, type Next, type Seed } from './series.ts'
import type { Write } from './writes.ts'
import type { Spot } from './writing.ts'

const most = 2_000_000
const isBlank = (cell: Cell | undefined): boolean =>
  cell === undefined || (cell.typed === null && cell.formula === undefined && cell.spilledFrom === undefined)
export function filledWith(
  book: WorkbookReader,
  sheet: SheetReader,
  box: Box,
  direction: Side,
  mode: 'copy' | 'series',
  from: number | undefined,
  later?: readonly RawEdit[],
): Pasted | Refusal<'invalid' | 'unsupported'> {
  const down = direction === 'down' || direction === 'up',
    backwards = direction === 'up' || direction === 'left',
    lines = down ? span(box.fromRow, box.toRow) : span(box.fromColumn, box.toColumn),
    others = down ? span(box.fromColumn, box.toColumn) : span(box.fromRow, box.toRow)
  if (lines.length * others.length > most)
    return refuse('invalid', `That is more than ${most} cells. Fill a smaller range`)
  const ordered = backwards ? lines.toReversed() : lines
  const spot = (line: number, other: number): Spot | undefined => {
    const row = sheet.rows.keyAt(down ? line : other),
      column = sheet.columns.keyAt(down ? other : line)
    return row === undefined || column === undefined ? undefined : { row, column }
  }
  const blank = (line: number): boolean =>
      others.every((other) => {
        const s = spot(line, other)
        return s === undefined || isBlank(sheet.cell(s.row, s.column))
      }),
    firstBlank = (mode === 'copy' ? ordered.slice(0, 1) : ordered).findIndex(blank)
  const seeds = from ?? (firstBlank < 0 || mode === 'copy' ? 1 : firstBlank)
  if (seeds < 1 || firstBlank === 0)
    return refuse(
      'invalid',
      `The ${down ? 'row' : 'column'} to fill from is empty. The range begins with the cells to fill from`,
    )
  if (seeds >= ordered.length)
    return refuse(
      'invalid',
      'The range has nothing left to fill. It holds the cells to fill from, and the cells to fill',
    )
  const writes: Write[] = [],
    looks = new LookList(),
    values = new BecameValues(book),
    refused = refusingFormulas(book, later),
    style = (s: Spot): number => sheet.cell(s.row, s.column)?.style ?? inheritedStyle(sheet, s.row, s.column)
  const filling = ordered.slice(0, seeds),
    [near = 0] = filling,
    far = filling.at(-1) ?? near,
    lead = { from: Math.min(near, far), to: Math.max(near, far) },
    seedBox = down
      ? { ...box, fromRow: lead.from, toRow: lead.to }
      : { ...box, fromColumn: lead.from, toColumn: lead.to }
  const taken: Taken = {
    box: seedBox,
    has: (s) => {
      const at = boxIn(sheet, { fromRow: s.row, toRow: s.row, fromColumn: s.column, toColumn: s.column })
      return at !== undefined && contains(seedBox, at)
    },
  }
  for (const other of others) {
    const sources = ordered.slice(0, seeds).map((line) => ({ line, spot: spot(line, other) })),
      next =
        mode === 'series'
          ? seriesOf(
              book,
              sheet,
              sources.map((s) => s.spot),
              backwards ? -1 : 1,
            )
          : undefined
    for (const [i, line] of ordered.slice(seeds).entries()) {
      const target = spot(line, other),
        source = sources[i % seeds]
      if (target === undefined || source?.spot === undefined) continue
      const cell = sheet.cell(source.spot.row, source.spot.column),
        by = line - source.line,
        was = sheet.cell(target.row, target.column)
      if (style(source.spot) !== style(target)) looks.add(book, target, style(source.spot))
      if (next !== undefined && cell?.formula === undefined) {
        writes.push({ ...target, content: { typed: lastingScalar(next(i + 1)) } })
        continue
      }
      const made = shiftedContent(book, cell, source.spot, {
        by: down ? { rows: by, columns: 0 } : { rows: 0, columns: by },
        from: sheet,
        to: sheet,
        taken,
        values,
        refused,
      })
      if (isRefusal(made)) return made
      if (!isBlank(cell) || !isBlank(was)) writes.push({ ...target, content: made })
    }
  }
  const found = looks.looks
  return { sheet: sheet.id, writes, ...values.taken, ...(found === undefined ? {} : { looks: found }) }
}
function seriesOf(
  book: WorkbookReader,
  sheet: SheetReader,
  spots: readonly (Spot | undefined)[],
  alone: 1 | -1,
): Next | undefined {
  const seeds = spots.map((s): Seed | undefined => {
      const cell = s === undefined ? undefined : sheet.cell(s.row, s.column)
      return cell === undefined || cell.formula !== undefined || cell.typed === null
        ? undefined
        : {
            value: cell.typed,
            kind:
              typeof cell.typed === 'number' && isDateFormat(readFormat(book.style(cell.style).numberFormat))
                ? 'date'
                : 'number',
          }
    }),
    given = seeds.filter((s) => s !== undefined)
  return given.length === seeds.length ? seriesFrom(given, book.calculation.date1904, alone) : undefined
}
