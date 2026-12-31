import { Schema } from 'effect'
import type { Context } from '@office/core'
import { child, numberAt, withAttributes, withChildren, type Element } from '@office/ooxml'
import type { CellPlace } from '../model/address.ts'
import type { Palette } from '../model/colour.ts'
import type { DeckReader } from '../model/deck.ts'
import { TableRowId } from '../model/ids.ts'
import type { Surroundings } from '../model/inherit.ts'
import { ownId } from '../model/names.ts'
import { officeStyle } from '../model/office-table-style.ts'
import { order } from '../model/order.data.ts'
import { replaced } from '../model/pieces.ts'
import { cellsOf, gridOf, rowsOf, withGrid, withRows } from '../model/table-cells.ts'
import { columnIds, rowIds } from '../model/table-ids.ts'
import { cellLook, ownBorder, type TableShape } from '../model/table-look.ts'
import { stylesOf, usedStyle } from '../model/table-styles.ts'
import { newName } from '../model/targets.ts'
import { bodyText, paragraphsOf, runSettings, runsOf } from '../model/text-body.ts'
import { styleLayers } from '../model/text-layers.ts'
import { withArrivedMarks } from './arrived-marks.ts'
import { cellWithoutNoise, type CellOn } from './look-without-noise.ts'
import { matchLists, type Listed, type Matched } from './matched-lists.ts'
import type { Marks } from './merged-paragraph.ts'
import { mergedText } from './merged-text.ts'
import { sameMeaning, valueAt } from './same-meaning.ts'
import { wordsIn } from './saving-program.ts'
import { overMaybe } from './three-way.ts'
import type { Precision } from './without-noise.ts'
const readTableRowId = Schema.decodeUnknownSync(TableRowId)

export interface TableOn {
  readonly table: Element
  readonly deck: DeckReader
  readonly around: Surroundings
  readonly palette: Palette
}
export interface ThreeTables {
  readonly mine: Element
  readonly gave: TableOn
  readonly came: TableOn
  readonly precision: Precision
  readonly marks: (cell: CellPlace | undefined) => Marks
  readonly ids: Pick<Context, 'ids'>
}
export interface ChangedCell {
  readonly cell: CellPlace
  readonly element: Element
}
export interface MergedTable {
  readonly structure: Element | undefined
  readonly cells: readonly ChangedCell[]
  readonly twins: readonly TableRowId[]
  readonly unsure: boolean
}

const textIn = (cell: Element | undefined): string => bodyText(child(cell, 'a:txBody'))
const officeId = (e: Element): string | undefined => {
  const id = e.attributes[ownId]
  return id !== undefined && /^[wg]_x/.test(id) ? id : undefined
}
const listed = (e: Element, texts: readonly string[]): Listed => ({
  id: officeId(e),
  kind: 'line',
  print: JSON.stringify(texts),
  text: texts.join(' ').trim(),
  words: texts.flatMap((t, i) => wordsIn(t).flatMap((w) => [w, `${i} ${w}`])),
})
const rowLines = (table: Element): readonly Listed[] => rowsOf(table).map((r) => listed(r, cellsOf(r).map(textIn)))
const columnLines = (table: Element): readonly Listed[] =>
  gridOf(table).map((g, i) =>
    listed(
      g,
      rowsOf(table).map((r) => textIn(cellsOf(r)[i])),
    ),
  )
const inStep = (m: Matched, count: number): boolean => m.oldOf.length === count && m.oldOf.every((i, j) => i === j)

class CellLooks {
  readonly #on: TableOn
  readonly #shape: TableShape
  constructor(on: TableOn) {
    this.#on = on
    const id = usedStyle(on.table),
      style =
        id === undefined
          ? undefined
          : (stylesOf(on.deck).find((s) => s.attributes['styleId']?.toLowerCase() === id.toLowerCase()) ??
            officeStyle(id))
    this.#shape = {
      rows: rowsOf(on.table).length,
      columns: gridOf(on.table).length,
      settings: child(on.table, 'a:tblPr'),
      style,
    }
  }
  readonly words = (row: number, column: number) => ({
    layers: styleLayers(
      this.#on.around,
      undefined,
      cellLook(this.#shape, row, column, this.#on.around, this.#on.palette).words,
    ),
    palette: this.#on.palette,
    theme: this.#on.around.theme,
  })
  readonly look = (row: number, column: number): CellOn => {
    const { palette, around, table } = this.#on,
      look = cellLook(this.#shape, row, column, around, palette),
      beside = (r: number, c: number): Element | undefined => child(cellsOf(rowsOf(table)[r] ?? table)[c], 'a:tcPr')
    return {
      palette,
      fill: look.fill,
      borders: {
        left: ownBorder(beside(row, column - 1), 'right', palette) ?? look.borders.left,
        right: ownBorder(beside(row, column + 1), 'left', palette) ?? look.borders.right,
        top: ownBorder(beside(row - 1, column), 'bottom', palette) ?? look.borders.top,
        bottom: ownBorder(beside(row + 1, column), 'top', palette) ?? look.borders.bottom,
      },
    }
  }
}
function heightItNeeds(row: Element, widths: readonly number[]): number {
  return Math.max(
    0,
    ...cellsOf(row).map((cell, i) => {
      const settings = child(cell, 'a:tcPr'),
        inside = (name: string, usual: number): number => numberAt(settings, name) ?? usual,
        width = Math.max(1, (widths[i] ?? 0) - inside('marL', 91_440) - inside('marR', 91_440))
      const lines = paragraphsOf(child(cell, 'a:txBody')).map((p) => {
        const [first] = runsOf(p),
          size = (numberAt(runSettings(first?.element) ?? child(p, 'a:endParaRPr'), 'sz') ?? 1800) * 127
        return (
          size *
          1.3 *
          Math.max(1, Math.ceil((runsOf(p).reduce((sum, r) => sum + r.text.length, 0) * size * 0.55) / width))
        )
      })
      return lines.reduce((a, b) => a + b, 0) + inside('marT', 45_720) + inside('marB', 45_720)
    }),
  )
}
export const gridIsRegular = (table: Element): boolean =>
  rowsOf(table).every((r) => cellsOf(r).length === gridOf(table).length)

export function mergedTable({ mine, gave, came, precision, marks, ids }: ThreeTables): MergedTable {
  const rows = matchLists(rowLines(gave.table), rowLines(came.table), precision.keepsItAll),
    columns = matchLists(columnLines(gave.table), columnLines(came.table), precision.keepsItAll),
    looks = { gave: new CellLooks(gave), came: new CellLooks(came) }
  const ourRows = rowsOf(mine),
    ourColumns = gridOf(mine),
    names = { rows: rowIds(mine), columns: columnIds(mine) },
    oldRows = rowsOf(gave.table),
    oldColumns = gridOf(gave.table),
    taken = new Set<string>([...names.rows, ...names.columns]),
    cells: ChangedCell[] = []
  const nameFor = (e: Element, prefix: 'w_' | 'g_'): string => {
    const own = officeId(e),
      name = own === undefined || taken.has(own) ? `${prefix}${newName(ids)}` : own
    taken.add(name)
    return name
  }
  const newCell = (cell: Element): Element => withArrivedMarks(cell, marks(undefined).arrives),
    apart = (a: number | undefined, b: number | undefined): boolean =>
      Math.abs((a ?? 0) - (b ?? 0)) > (precision.keepsItAll ? 0 : 800)
  const grid = gridOf(came.table).map((g, j) => {
    const i = columns.oldOf[j],
      own = i === undefined ? undefined : ourColumns[i],
      was = i === undefined ? undefined : oldColumns[i]
    return own === undefined
      ? withAttributes(g, { [ownId]: nameFor(g, 'g_') })
      : apart(numberAt(was, 'w'), numberAt(g, 'w'))
        ? withAttributes(own, { w: g.attributes['w'] })
        : own
  })
  const widths = grid.map((g) => numberAt(g, 'w') ?? 0)
  const next = rowsOf(came.table).map((r, j) => {
    const i = rows.oldOf[j],
      own = i === undefined ? undefined : ourRows[i],
      was = i === undefined ? undefined : oldRows[i],
      now = cellsOf(r)
    if (own === undefined || was === undefined || i === undefined)
      return withAttributes(
        withChildren(
          r,
          r.children.map((c) => (typeof c !== 'string' && c.name === 'a:tc' ? newCell(c) : c)),
        ),
        { [ownId]: nameFor(r, 'w_') },
      )
    const ours = cellsOf(own),
      old = cellsOf(was),
      kept = now.map((cell, c) => {
        const from = columns.oldOf[c],
          mineCell = from === undefined ? undefined : ours[from],
          oldCell = from === undefined ? undefined : old[from],
          row = names.rows[i],
          column = from === undefined ? undefined : names.columns[from]
        if (
          from === undefined ||
          mineCell === undefined ||
          oldCell === undefined ||
          row === undefined ||
          column === undefined
        )
          return newCell(cell)
        const span = withSpans(mineCell, oldCell, cell)
        if (sameMeaning(oldCell, cell) || (!precision.keepsItAll && isCovered(oldCell) && isCovered(cell))) return span
        const settings = {
            mine: child(mineCell, 'a:tcPr'),
            gave: child(oldCell, 'a:tcPr'),
            came: child(cell, 'a:tcPr'),
          },
          body = child(mineCell, 'a:txBody')
        const look = overMaybe(
          settings.mine,
          settings.gave,
          cellWithoutNoise(
            settings.gave,
            settings.came,
            { gave: looks.gave.look(i, from), came: looks.came.look(j, c) },
            precision,
          ),
        )
        const isBlank = (c: Element): boolean => bodyText(child(c, 'a:txBody')).trim() === '',
          text =
            !precision.keepsItAll && isBlank(oldCell) && isBlank(cell)
              ? body
              : mergedText(
                  { mine: body, gave: child(oldCell, 'a:txBody'), came: child(cell, 'a:txBody') },
                  { gave: looks.gave.words(i, from), came: looks.came.words(j, c), precision },
                  marks({ row, column }),
                  undefined,
                )
        if (!sameMeaning(text, body) || !sameMeaning(look, settings.mine))
          cells.push({
            cell: { row, column },
            element: replaced(
              replaced(span, ['a:txBody'], text === undefined ? [] : [text], order.cell),
              ['a:tcPr'],
              look === undefined ? [] : [look],
              order.cell,
            ),
          })
        return span
      })
    const before = numberAt(was, 'h') ?? 0,
      height = numberAt(r, 'h') ?? 0,
      taller =
        apart(before, height) && (precision.keepsItAll || height < before || height > heightItNeeds(r, widths) * 1.1),
      sameCells = kept.length === ours.length && kept.every((c, n) => c === ours[n])
    const celled = sameCells
      ? own
      : withChildren(own, [...kept, ...own.children.filter((c) => typeof c === 'string' || c.name !== 'a:tc')])
    return taller ? withAttributes(celled, { h: String(height) }) : celled
  })
  const about = {
      mine: child(mine, 'a:tblPr'),
      gave: child(gave.table, 'a:tblPr'),
      came: child(came.table, 'a:tblPr'),
    },
    settings = precision.keepsItAll ? overMaybe(about.mine, about.gave, about.came) : about.mine
  const same =
      inStep(rows, ourRows.length) &&
      inStep(columns, ourColumns.length) &&
      next.every((r, i) => r === ourRows[i]) &&
      grid.every((g, i) => g === ourColumns[i]),
    shaped = same ? mine : withRows(withGrid(mine, grid), next)
  const whole =
    settings === about.mine
      ? shaped
      : replaced(shaped, ['a:tblPr'], settings === undefined ? [] : [settings], order.table)
  const changed = new Set(cells.map((c) => c.cell.row)),
    twins = rows.twins
      .filter((group) =>
        group.some((i) => rows.nowOf[i] === undefined || changed.has(names.rows[i] ?? readTableRowId('w_0'))),
      )
      .flatMap((group) =>
        group.flatMap((i) => {
          const id = names.rows[i]
          return id === undefined ? [] : [id]
        }),
      )
  return {
    structure: whole === mine ? undefined : whole,
    cells,
    twins,
    unsure: rows.unsure.size + columns.unsure.size > 0 && !same,
  }
}
const isCovered = (cell: Element): boolean => ['hMerge', 'vMerge'].some((n) => valueAt(cell, n) === '1')
const spans = ['gridSpan', 'rowSpan', 'hMerge', 'vMerge'] as const
function withSpans(mine: Element, gave: Element, came: Element): Element {
  const bare = (e: Element): Element => ({
    name: e.name,
    attributes: Object.fromEntries(
      spans.flatMap((n) => {
        const value = e.attributes[n]
        return value === undefined ? [] : [[n, value]]
      }),
    ),
    children: [],
  })
  return sameMeaning(bare(gave), bare(came))
    ? mine
    : withAttributes(mine, Object.fromEntries(spans.map((n) => [n, came.attributes[n]])))
}
