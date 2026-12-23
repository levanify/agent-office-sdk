import { element, withAttributes, type Element } from '@office/ooxml'
import type { Box } from '../model/address.ts'
import { largest } from '../model/extremes.ts'
import { mostColumns } from '../model/ids.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { columnRuns } from './column-sizes.ts'
import type { OdsLines } from './ods-lines.ts'
import { boxIn } from './places.ts'

export type FilledRow = ReadonlyMap<number, Element>
interface Given {
  readonly book: WorkbookReader
  readonly sheet: SheetReader
  readonly filled: ReadonlyMap<number, FilledRow>
  readonly lines: OdsLines
}
const repeated = (what: 'columns' | 'rows', count: number) => ({
  [`table:number-${what}-repeated`]: count === 1 ? undefined : count,
})
const usualWidth = 8.43

function columnsOf({ book, sheet, lines }: Given, used: number): readonly Element[] {
  const { standardWidth } = sheet.parts,
    found: Element[] = []
  let next = 1
  const add = (to: number, width: number, hidden = false): void => {
    if (to < next) return
    found.push(
      element('table:table-column', {
        'table:style-name': lines.nameOf('column', width),
        'table:visibility': hidden ? 'collapse' : undefined,
        ...repeated('columns', to - next + 1),
      }),
    )
    next = to + 1
  }
  for (const { from, to, size } of columnRuns({ book, sheet })) {
    if (size.size === undefined && !size.hidden) continue
    add(from - 1, standardWidth)
    add(to, size.size ?? standardWidth, size.hidden)
  }
  add(Math.abs(standardWidth - usualWidth) < 0.005 ? used : mostColumns, standardWidth)
  return found
}
const covered = 'table:covered-table-cell'
function rowOf(row: number, filled: FilledRow | undefined, merged: readonly Box[]): readonly Element[] {
  const cells: Element[] = [],
    columns = [...(filled?.keys() ?? [])].sort((a, b) => a - b)
  let next = 1,
    at = 0
  const blank = (to: number, name: string): void => {
    if (to >= next) cells.push(element(name, repeated('columns', to - next + 1)))
    next = Math.max(next, to + 1)
  }
  const upTo = (to: number, name: string): void => {
    for (let column = columns[at]; column !== undefined && column <= to; column = columns[++at]) {
      blank(column - 1, name)
      const cell = filled?.get(column)
      if (cell !== undefined) cells.push({ ...cell, name })
      next = column + 1
    }
    if (to !== Infinity) blank(to, name)
  }
  for (const box of [...merged].sort((a, b) => a.fromColumn - b.fromColumn)) {
    if (box.fromColumn < next) continue
    upTo(box.fromColumn - 1, 'table:table-cell')
    if (box.fromRow === row) {
      cells.push(
        withAttributes(filled?.get(box.fromColumn) ?? element('table:table-cell'), {
          'table:number-columns-spanned': box.toColumn - box.fromColumn + 1,
          'table:number-rows-spanned': box.toRow - box.fromRow + 1,
        }),
      )
      if (columns[at] === box.fromColumn) at++
      next = box.fromColumn + 1
    }
    upTo(box.toColumn, covered)
  }
  upTo(Infinity, 'table:table-cell')
  return cells
}
interface RowLook {
  readonly style: string
  readonly hidden: boolean
}
const isAlike = (a: RowLook | undefined, b: RowLook): boolean => a?.style === b.style && a?.hidden === b.hidden
export function odsTable(given: Given): Element {
  const { sheet, filled, lines } = given,
    merges = sheet.parts.merges.flatMap((area) => boxIn(sheet, area) ?? []).sort((a, b) => a.fromRow - b.fromRow),
    sizes = new Map(
      [...sheet.rowSizes].flatMap(([key, size]) => {
        const row = sheet.rows.positionOf(key)
        if (row === undefined || (size.size === undefined && !size.hidden)) return []
        const isFitted = size.size === undefined || size.measured === true,
          style = lines.nameOf('row', size.size ?? sheet.parts.standardHeight, isFitted)
        return [[row, { style, hidden: size.hidden }] as const]
      }),
    ),
    used = largest(
      [...[...filled.values()].flatMap((cells) => [...cells.keys()]), ...merges.map((m) => m.toColumn)],
      1,
    ),
    starts = new Set([1])
  for (const row of filled.keys()) starts.add(row).add(row + 1)
  for (const [row, size] of sizes) {
    if (!isAlike(sizes.get(row - 1), size)) starts.add(row)
    if (!isAlike(sizes.get(row + 1), size)) starts.add(row + 1)
  }
  for (const box of merges)
    starts
      .add(box.fromRow)
      .add(box.fromRow + 1)
      .add(box.toRow + 1)
  let open: Box[] = [],
    opened = 0
  const ordered = [...starts].sort((a, b) => a - b),
    rows = ordered.flatMap((row, i) => {
      const next = ordered[i + 1]
      if (next === undefined && i > 0) return []
      open = open.filter((box) => box.toRow >= row)
      for (let box = merges[opened]; box !== undefined && box.fromRow <= row; box = merges[++opened]) open.push(box)
      const cells = rowOf(row, filled.get(row), open)
      return [
        element(
          'table:table-row',
          {
            'table:style-name': sizes.get(row)?.style,
            'table:visibility': sizes.get(row)?.hidden === true ? 'collapse' : undefined,
            ...repeated('rows', (next ?? row + 1) - row),
          },
          cells.length === 0 ? [element('table:table-cell')] : cells,
        ),
      ]
    })
  const style = sheet.visibility === 'visible' ? undefined : lines.hiddenTable()
  return element('table:table', { 'table:name': sheet.name, 'table:style-name': style }, [
    ...columnsOf(given, used),
    ...rows,
  ])
}
