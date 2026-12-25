import { addAll } from '../model/extremes.ts'
import { placeFrom, some, type NonEmpty, type Place, type Touch, type What } from '@office/core'
import type { Box } from '../model/address.ts'
import { areaIn, boxIn, compact, contains, crosses, meet } from '../model/boxes.ts'
import { loadFormula, referencesIn } from '../calculator/formula-text.ts'
import { shownValue, type Cell, type Formula, type Scalar } from '../model/cell.ts'
import { mostColumns, mostRows, type ColumnKey, type RowKey, type SheetId } from '../model/ids.ts'
import { isWord, meaningOf } from '../model/meaning-of-words.ts'
import { layoutIn } from '../model/meaning.ts'
import {
  placeFromCorner,
  placeOfArea,
  placeOfCell,
  placeOfEdges,
  placeOfHeading,
  placeOfNotes,
  placeOfNumbers,
  placeOfTable,
} from '../model/place.ts'
import { tableBoxes } from '../model/table-area.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import type { Home, Reached } from '../model/kept-reach.ts'
import { RuleAreas } from '../model/rule-areas.ts'
import { reachOf } from './reach-of-formulas.ts'
import { doomed } from './runs.ts'
import type { Content } from './step.ts'
import { inheritedStyle } from '../model/inherited-style.ts'
import { formatsAfterGrowth } from './table-rules.ts'
import { Arriving, edgesClosed, growthsBy, linesContinued, tablesBeside } from './table-growth.ts'
import type { Looks } from './paste.ts'
import { headingText, namesAdded, namesWritten, wantedHeading } from './heading-names.ts'
import type { Table } from '../model/sheet-parts.ts'

type Way = 'writes' | 'uses'
export interface Coming {
  readonly row: RowKey
  readonly column: ColumnKey
  readonly typed: Scalar
  readonly formula: Formula | undefined
  readonly spilledFrom?: Cell['spilledFrom']
}
export const coming = (row: RowKey, column: ColumnKey, content: Content | undefined): Coming => ({
  row,
  column,
  typed: content?.typed ?? null,
  formula: content?.formula === undefined ? undefined : loadFormula(content.formula),
  spilledFrom: content?.spilledFrom,
})
const counts = (cell: Pick<Coming, 'typed' | 'formula' | 'spilledFrom'> | undefined): boolean =>
  cell !== undefined && (cell.formula !== undefined || cell.spilledFrom !== undefined || typeof cell.typed === 'number')
const spills = (cell: Pick<Coming, 'formula'> | undefined): boolean => cell?.formula?.kind === 'dynamic'

export class Touches {
  readonly #book: WorkbookReader
  readonly #found: Touch[] = []
  constructor(book: WorkbookReader) {
    this.#book = book
  }
  readonly writes = (place: Place, what: What): void => {
    this.#found.push({ writes: place, what })
  }
  readonly uses = (place: Place, what: What): void => {
    this.#found.push({ uses: place, what })
  }
  readonly take = (touches: readonly Touch[]): void => {
    addAll(this.#found, touches)
  }
  readonly joins = (place: Place): void => {
    this.#found.push({ joins: place })
  }
  readonly opens = (above: Place | 'start', below: Place | 'end'): void => {
    this.#found.push({ opens: [above, below] })
  }
  readonly boxes = (sheet: SheetReader, boxes: readonly Box[], way: Way, what: What): void => {
    for (const box of compact(boxes)) {
      const area = areaIn(sheet, box)
      if (area !== undefined) this[way](placeOfArea(sheet.id, area), what)
    }
  }
  readonly notes = (sheet: SheetReader, boxes: readonly Box[], way: Way = 'writes'): void => {
    this.#attached(sheet, boxes, way, 'content')
  }
  readonly linksAndRules = (sheet: SheetReader, boxes: readonly Box[], way: Way | 'adds' = 'writes'): void => {
    this.#attached(sheet, boxes, way === 'uses' ? way : 'writes', 'format')
    if (way === 'writes') this.cuts(sheet, ...boxes)
  }
  readonly cuts = (sheet: SheetReader, ...boxes: readonly Box[]): void => {
    if (boxes.length === 0) return
    const wholes = sheet.areasWithRules?.(boxes) ?? new RuleAreas().crossing(sheet, '', boxes)
    for (const box of boxes) for (const whole of wholes) this.#cut(sheet, box, whole)
  }
  readonly #cut = (sheet: SheetReader, box: Box, whole: Box): void => {
    const part = meet(whole, box)
    if (part === undefined || contains(box, whole)) return
    if (part.fromRow > whole.fromRow || part.toRow < whole.toRow)
      this.edges(
        sheet,
        { ...part, fromRow: Math.max(whole.fromRow, part.fromRow - 1), toRow: Math.min(whole.toRow, part.toRow + 1) },
        'uses',
      )
    if (part.fromColumn > whole.fromColumn || part.toColumn < whole.toColumn)
      this.edges(
        sheet,
        {
          ...part,
          fromColumn: Math.max(whole.fromColumn, part.fromColumn - 1),
          toColumn: Math.min(whole.toColumn, part.toColumn + 1),
        },
        'uses',
      )
  }
  readonly #attached = (sheet: SheetReader, boxes: readonly Box[], way: Way, what: What): void => {
    for (const box of boxes) {
      const area = areaIn(sheet, box)
      if (area !== undefined) this[way](placeOfNotes(sheet.id, area), what)
    }
  }
  readonly edges = (sheet: SheetReader, box: Box, way: Way): void => {
    const area = areaIn(sheet, box)
    if (area !== undefined) this[way](placeOfEdges(sheet.id, area), 'existence')
  }
  readonly closed = (sheet: SheetReader, hole: Box, way: 'rows' | 'columns'): void => {
    this.edges(
      sheet,
      way === 'rows'
        ? { ...hole, fromRow: Math.max(1, hole.fromRow - 1), toRow: Math.min(mostRows, hole.toRow + 1) }
        : { ...hole, fromColumn: Math.max(1, hole.fromColumn - 1), toColumn: Math.min(mostColumns, hole.toColumn + 1) },
      'uses',
    )
  }
  readonly tables = (sheet: SheetReader, where: (box: Box) => boolean): void => {
    for (const { table, box } of tableBoxes(sheet))
      if (where(box))
        for (const what of ['existence', 'meaning'] as const) this.uses(placeOfTable(sheet.id, table.id), what)
  }
  done(otherwise: Touch): NonEmpty<Touch> {
    const seen = new Map(this.#found.map((t) => [JSON.stringify(t), t]))
    return some([...seen.values()]) ?? [otherwise]
  }

  readonly headings = (table: Table, names: readonly string[], way: Way = 'writes'): void => {
    for (const name of names) this[way](placeOfHeading(table.id, name), 'content')
  }
  readonly contents = (id: SheetId, list: readonly Coming[], tables: 'stay' | 'may grow' = 'stay'): void => {
    const sheet = this.#book.sheet(id)
    if (sheet === undefined) return
    const at = list.flatMap((c) => {
      const row = sheet.rows.positionOf(c.row),
        column = sheet.columns.positionOf(c.column)
      return row === undefined || column === undefined
        ? []
        : [
            {
              ...c,
              at: { fromRow: row, toRow: row, fromColumn: column, toColumn: column },
              was: sheet.cell(c.row, c.column),
            },
          ]
    })
    this.boxes(
      sheet,
      at.map((c) => c.at),
      'writes',
      'content',
    )
    if (at.length < list.length)
      this.formulas(
        id,
        list.flatMap((c) =>
          c.formula === undefined ||
          (sheet.rows.positionOf(c.row) !== undefined && sheet.columns.positionOf(c.column) !== undefined)
            ? []
            : [c.formula],
        ),
      )
    this.tables(sheet, (box) =>
      at.some(
        (c) =>
          crosses(c.at, { ...box, toRow: box.fromRow }) ||
          crosses(c.at, { ...box, fromRow: box.toRow + 1, toRow: box.toRow + 1 }) ||
          crosses(c.at, { ...box, fromColumn: box.toColumn + 1, toColumn: box.toColumn + 1 }),
      ),
    )
    this.boxes(sheet, linesContinued(sheet, list), 'uses', 'content')
    if (tables === 'stay')
      for (const table of tablesBeside(
        sheet,
        at.filter((c) => c.typed !== null || c.formula !== undefined).map((c) => c.at),
      ))
        this.writes(placeOfTable(id, table), 'meaning')
    for (const table of sheet.parts.tables) {
      const written = new Map(
        table.headings
          ? list.flatMap((c) => (c.row === table.area.fromRow ? [[c.column, wantedHeading(c)] as const] : []))
          : [],
      )
      for (const [column, { tried }] of namesWritten(table, written))
        this.headings(table, [...tried, ...table.columns.flatMap((c) => (c.column === column ? [c.name] : []))])
    }
    if (tables === 'may grow' && sheet.parts.tables.length > 0)
      for (const { table, taken, read, columns } of growthsBy(this.#book, sheet, Arriving.with(sheet, list))) {
        this.boxes(sheet, read, 'uses', 'content')
        this.boxes(sheet, taken, 'uses', 'existence')
        const { affected } = formatsAfterGrowth(sheet, table, taken)
        this.boxes(sheet, affected, 'writes', 'format')
        this.linksAndRules(sheet, affected)
        const wanted = columns.map((column) => {
          const own = list.find((c) => c.row === table.area.fromRow && c.column === column)
          return table.headings
            ? own === undefined
              ? headingText(sheet.cell(table.area.fromRow, column))
              : wantedHeading(own)
            : ''
        })
        this.headings(
          table,
          namesAdded(table, wanted).flatMap((given) => given.tried),
          'uses',
        )
      }
    this.boxes(
      sheet,
      at.filter(counts).map((c) => c.at),
      'uses',
      'meaning',
    )
    this.#comeOrGo(
      sheet,
      at.filter((c) => counts(c) !== counts(c.was) || spills(c) || spills(c.was)).map((c) => c.at),
    )
    this.formulas(
      id,
      at.flatMap((c) => (c.formula === undefined ? [] : [c.formula])),
    )
    this.#added(
      id,
      at.flatMap((c) => c.formula ?? []),
    )
    for (const { was, row, column } of at)
      if (was?.formula !== undefined) this.#added(id, [was.formula], { row, column })
    this.#words(
      sheet,
      at
        .filter((c) => isWord(c.typed) || (c.was !== undefined && isWord(shownValue(c.was))))
        .map((c) => ({
          row: c.at.fromRow,
          column: c.at.fromColumn,
          words: [c.typed, c.was === undefined ? null : shownValue(c.was)],
        })),
    )
  }
  readonly looks = (sheet: SheetReader, looks: Looks | undefined): void => {
    if (looks === undefined) return
    const boxes: Box[] = [],
      numbers: Box[] = []
    for (const { row, column, style } of looks.cells) {
      const r = sheet.rows.positionOf(row),
        c = sheet.columns.positionOf(column),
        was = this.#book.style(sheet.cell(row, column)?.style ?? inheritedStyle(sheet, row, column)).numberFormat
      if (r === undefined || c === undefined) continue
      const box = { fromRow: r, toRow: r, fromColumn: c, toColumn: c }
      boxes.push(box)
      if (looks.styles[style]?.numberFormat !== was) numbers.push(box)
    }
    this.boxes(sheet, boxes, 'writes', 'format')
    this.boxes(sheet, numbers, 'writes', 'meaning')
  }
  readonly #comeOrGo = (sheet: SheetReader, boxes: readonly Box[]): void => {
    const list = compact(boxes)
    for (const total of reachOf(this.#book).totalsOver(sheet.id, [...list, ...underTables(sheet, list)]))
      this.joins(placeOfCell(total.sheet, total.row, total.column))
    for (const box of list) {
      const area = areaIn(sheet, box)
      if (area !== undefined) this.writes(placeOfNumbers(sheet.id, area), 'meaning')
    }
  }
  readonly #added = (home: SheetId, formulas: readonly Formula[], cell?: Pick<Coming, 'row' | 'column'>): void => {
    for (const { sheet, boxes } of this.#boxesOf(
      formulas.length === 0 ? [] : this.#addedIn(formulas, { sheet: home, ...cell }),
    )) {
      this.boxes(sheet, boxes, 'uses', 'existence')
      for (const box of compact(boxes)) {
        const area = areaIn(sheet, box)
        if (area !== undefined) this.uses(placeOfNumbers(sheet.id, area), 'meaning')
      }
    }
  }
  readonly #addedIn = (formulas: readonly Formula[], home: Home): readonly Reached[] => {
    const reach = reachOf(this.#book)
    return formulas.flatMap((formula) => reach.added(formula, home))
  }
  readonly #boxesOf = (
    references: readonly Reached[],
  ): readonly { readonly sheet: SheetReader; readonly boxes: readonly Box[] }[] => {
    const found = new Map<SheetId, Box[]>()
    for (const { on, area } of references) {
      const sheet = this.#book.sheet(on),
        box = sheet === undefined ? undefined : boxIn(sheet, area),
        list = found.get(on)
      if (box !== undefined) {
        if (list === undefined) found.set(on, [box])
        else list.push(box)
      }
    }
    return [...found].flatMap(([on, boxes]) => {
      const sheet = this.#book.sheet(on)
      return sheet === undefined ? [] : [{ sheet, boxes }]
    })
  }
  readonly formulas = (home: SheetId, formulas: readonly Formula[]): void => {
    const reach = formulas.length === 0 ? undefined : reachOf(this.#book),
      reads = reach === undefined ? [] : formulas.flatMap((formula) => reach.all(formula, { sheet: home }))
    if (reach !== undefined)
      for (const place of new Set(formulas.flatMap(reach.mentioned))) this.uses(place, 'existence')
    for (const { sheet = home, lastSheet, area, shape } of formulas.flatMap(referencesIn))
      if (lastSheet !== undefined) {
        this.uses(placeFrom(lastSheet), 'existence')
        this.uses(placeFromCorner(sheet, area, shape === 'rows' || shape === 'columns' ? shape : 'cells'), 'existence')
      }
    for (const { on, area, shape } of reads) {
      const sheet = this.#book.sheet(on)
      if (sheet === undefined || boxIn(sheet, area) === undefined)
        this.uses(placeOfArea(on, area, shape === 'rows' || shape === 'columns' ? shape : 'cells'), 'existence')
    }
    for (const { sheet, boxes } of this.#boxesOf(reads)) {
      this.boxes(sheet, boxes, 'uses', 'existence')
      this.boxes(sheet, boxes, 'uses', 'meaning')
    }
  }
  readonly #words = (
    sheet: SheetReader,
    list: readonly { readonly row: number; readonly column: number; readonly words: readonly Scalar[] }[],
  ): void => {
    if (list.length === 0) return
    const layout = layoutIn(this.#book, sheet),
      boxes: Box[] = []
    for (const { row, column, words } of list) addAll(boxes, meaningOf(sheet, layout, row, column, words))
    this.boxes(sheet, boxes, 'writes', 'meaning')
  }
  readonly linesGone = (id: SheetId, boxes: readonly Box[], way: 'rows' | 'columns'): void => {
    const sheet = this.#book.sheet(id)
    if (sheet === undefined) return
    const gone = doomed(
        boxes.map((box) =>
          way === 'rows'
            ? { first: box.fromRow, count: box.toRow - box.fromRow + 1 }
            : { first: box.fromColumn, count: box.toColumn - box.fromColumn + 1 },
        ),
      ),
      numbers: Box[] = [],
      formulas: (Pick<Coming, 'row' | 'column'> & { readonly formula: Formula })[] = [],
      words: { readonly row: number; readonly column: number; readonly words: readonly Scalar[] }[] = []
    for (const [key, line] of sheet.filledRows)
      for (const [column, cell] of line) {
        const row = sheet.rows.positionOf(key),
          at = sheet.columns.positionOf(column)
        if (row === undefined || at === undefined || !gone(way === 'rows' ? row : at)) continue
        if (cell.formula !== undefined) formulas.push({ row: key, column, formula: cell.formula })
        if (counts(cell)) numbers.push({ fromRow: row, toRow: row, fromColumn: at, toColumn: at })
        if (isWord(shownValue(cell))) words.push({ row, column: at, words: [shownValue(cell)] })
      }
    for (const box of compact(boxes)) {
      const area = areaIn(sheet, box)
      this.closed(sheet, box, way)
      if (area !== undefined) this.writes(placeOfArea(id, area, way), 'existence')
    }
    this.boxes(sheet, edgesClosed(sheet, boxes, way), 'uses', 'content')
    if (way === 'columns')
      for (const table of sheet.parts.tables)
        this.headings(
          table,
          table.columns.flatMap((c) => {
            return gone(sheet.columns.positionOf(c.column) ?? 0) ? [c.name] : []
          }),
        )
    this.#comeOrGo(sheet, numbers)
    for (const { formula, ...cell } of formulas) this.#added(id, [formula], cell)
    this.#words(sheet, words)
  }
}
const underTables = (sheet: SheetReader, boxes: readonly Box[]): readonly Box[] =>
  tableBoxes(sheet).flatMap(({ table, box }) =>
    table.totals
      ? []
      : boxes.flatMap((b) => {
          const part = meet(b, { ...box, fromRow: box.toRow + 1, toRow: box.toRow + 1 })
          return part === undefined ? [] : [{ ...part, fromRow: box.toRow, toRow: box.toRow }]
        }),
  )
export function closing(
  book: WorkbookReader,
  sheet: SheetId,
  boxes: readonly Box[],
  way: 'rows' | 'columns',
): NonEmpty<Touch> {
  const touches = new Touches(book)
  touches.linesGone(sheet, boxes, way)
  return touches.done({ writes: placeFrom(sheet), what: 'existence' })
}
