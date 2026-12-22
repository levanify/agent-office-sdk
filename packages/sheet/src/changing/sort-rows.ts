import { moveFormula } from '../calculator/formula-text.ts'
import type { Box } from '../model/address.ts'
import { areaIn, boxIn, meet, minus, span } from '../model/boxes.ts'
import type { Cell, Formula } from '../model/cell.ts'
import type { RowKey, SheetId } from '../model/ids.ts'
import { areaName, readAreaName } from '../model/place.ts'
import type { SheetReader } from '../model/workbook.ts'
import { each } from './follow-parts.ts'
import { words } from './lasting.ts'
import { splitSources } from './links-go.ts'
import { inheritedStyle } from '../model/inherited-style.ts'
import { columnRuns } from './new-keys.ts'
import type { Recording } from './recording.ts'
import { runsInOrder } from './sorting.ts'

const onlyOwnRow = (formula: Formula, home: SheetId, row: RowKey): boolean =>
  formula.parts.every(
    (p) =>
      typeof p === 'string' ||
      ((p.sheet ?? home) === home && p.area.fromRow === row && p.area.toRow === row && !p.fixed.fromRow) ||
      (p.fixed.fromRow && p.fixed.toRow),
  )
function keepBorders(to: Recording, style: number, under: number): number {
  const came = to.book.style(style),
    { borders } = to.book.style(under)
  return JSON.stringify(came.borders) === JSON.stringify(borders) ? style : to.book.numberOfStyle({ ...came, borders })
}
function rowsOf(box: Box, sorted: Box): readonly Box[] {
  const part = meet(box, sorted)
  if (part === undefined || (part.fromRow === sorted.fromRow && part.toRow === sorted.toRow)) return [box]
  return [
    ...Array.from({ length: part.toRow - part.fromRow + 1 }, (_, i) => ({
      ...part,
      fromRow: part.fromRow + i,
      toRow: part.fromRow + i,
    })),
    ...minus(box, part),
  ]
}
export function sortInto(to: Recording, id: SheetId, box: Box, order: readonly RowKey[], clipLinks: boolean): void {
  const sheet = to.sheet(id),
    targets = [...order].sort((a, b) => (sheet.rows.positionOf(a) ?? 0) - (sheet.rows.positionOf(b) ?? 0)),
    columns = Array.from(
      { length: Math.min(box.toColumn, Math.max(sheet.used.columns, box.fromColumn)) - box.fromColumn + 1 },
      (_, i) => sheet.columns.keyAt(box.fromColumn + i),
    ).filter((c) => c !== undefined)
  const landing = new Map(
      order.flatMap((from, i): readonly (readonly [RowKey, RowKey])[] => {
        const target = targets[i]
        return target === undefined || target === from ? [] : [[from, target]]
      }),
    ),
    was = new Map(
      [...landing.keys()].map((row) => [
        row,
        new Map(
          columns.map((c) => [
            c,
            { cell: sheet.cell(row, c), style: sheet.cell(row, c)?.style ?? inheritedStyle(sheet, row, c) },
          ]),
        ),
      ]),
    )
  for (const [from, target] of landing) {
    const by = (sheet.rows.positionOf(target) ?? 0) - (sheet.rows.positionOf(from) ?? 0)
    for (const column of columns) {
      const came = was.get(from)?.get(column),
        plain = inheritedStyle(sheet, target, column),
        style = keepBorders(to, came?.style ?? plain, was.get(target)?.get(column)?.style ?? plain)
      to.cell(
        id,
        target,
        column,
        came?.cell === undefined
          ? style === plain
            ? undefined
            : { typed: null, rich: undefined, formula: undefined, result: undefined, spilledFrom: undefined, style }
          : { ...moved(to, sheet, came.cell, { row: from, by }), style },
      )
    }
  }
  splitSources(to, id, (one) => rowsOf(one, box))
  followRows(to, id, clipLinks ? box : undefined, landing, new Set<number>(columns))
  const across = columnRuns(sheet.columns, [[box.fromColumn, box.toColumn]])
  if (landing.size > 0)
    to.went({
      sheet: id,
      onto: id,
      sorted: true,
      parts: [
        {
          from: { rows: runsInOrder([...landing.keys()]), columns: across },
          to: { rows: runsInOrder([...landing.values()]), columns: across },
        },
      ],
    })
}
function moved(
  to: Recording,
  sheet: SheetReader,
  cell: Cell,
  { row, by }: { readonly row: RowKey; readonly by: number },
): Cell {
  if (cell.formula === undefined) return cell
  return {
    ...cell,
    formula: moveFormula(cell.formula, { rows: by, columns: 0 }, { book: to.book, from: sheet, to: sheet }),
    result: onlyOwnRow(cell.formula, sheet.id, row) ? cell.result : { state: 'missing' },
  }
}
function followRows(
  to: Recording,
  id: SheetId,
  sorted: Box | undefined,
  landing: ReadonlyMap<RowKey, RowKey>,
  across: ReadonlySet<number>,
): void {
  const sheet = to.sheet(id),
    { parts } = sheet,
    { margin } = to.book
  to.part(
    id,
    'notes',
    each(parts.notes, (n) => {
      const row = landing.get(n.row)
      return row === undefined || !across.has(n.column) ? n : { ...n, row }
    }),
  )
  to.part(
    id,
    'links',
    parts.links.flatMap((link) => {
      const box = boxIn(sheet, link.area)
      if (box === undefined || landing.size === 0) return [link]
      if (sorted === undefined && (!across.has(link.area.fromColumn) || !across.has(link.area.toColumn))) return [link]
      const pieces =
        sorted === undefined
          ? span(box.fromRow, box.toRow).map((at) => ({ ...box, fromRow: at, toRow: at }))
          : rowsOf(box, sorted)
      let moved = false
      const mapped = []
      for (const piece of pieces) {
        const area = areaIn(sheet, piece)
        if (area === undefined) return [link]
        const row = area.fromRow === area.toRow && across.has(area.fromColumn) ? landing.get(area.fromRow) : undefined
        if (row !== undefined) moved = true
        mapped.push({ ...link, area: row === undefined ? area : { ...area, fromRow: row, toRow: row } })
      }
      return moved ? mapped : [link]
    }),
  )
  const follow = (at: string): string | undefined => {
    const named = readAreaName(at),
      row =
        named?.sheet !== id ||
        named.rows === undefined ||
        named.columns === undefined ||
        named.rows.from !== named.rows.to ||
        !across.has(named.columns.from)
          ? undefined
          : landing.get(named.rows.from)
    return row === undefined || named?.columns === undefined
      ? undefined
      : areaName(id, { fromRow: row, toRow: row, fromColumn: named.columns.from, toColumn: named.columns.to }, 'cells')
  }
  to.comments(
    margin.comments.flatMap((c) => {
      const at = follow(c.at)
      return at === undefined ? [] : [[c.id, { ...c, at: words(at) }] as const]
    }),
  )
  to.citedLinks(
    margin.links.flatMap((l) => {
      const at = follow(l.at)
      return at === undefined ? [] : [[l.id, { ...l, at: words(at) }] as const]
    }),
  )
  to.sources(
    margin.sources.flatMap((s) => {
      const at = follow(s.at)
      return at === undefined ? [] : [[s.id, { ...s, at: words(at) }] as const]
    }),
  )
}
