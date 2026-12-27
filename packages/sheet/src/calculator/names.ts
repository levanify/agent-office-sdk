import type { DefinedName, SheetReader, WorkbookReader } from '../model/workbook.ts'
import { readSpot } from '../model/address.ts'
import type { BesideCells } from '../model/beside-cells.ts'
import type { ErrorValue } from '../model/cell.ts'
import type { Table } from '../model/sheet-parts.ts'
import { Range, failures, rangesIn, type Value } from '../values/value.ts'
import type { CellNode, Pattern } from './cell-node.ts'
import type { Cells } from './cells.ts'
import { boxOfReference } from './formula-reference.ts'
import type { SheetWords } from './formula-tokens.ts'
import { namedIn, sheetMeant, type Naming } from './named-in.ts'
import type { Mention } from './mentions.ts'
import type { NamedFormula, Programs } from './programs.ts'
import { tableBox } from './table-box.ts'
import { wholeTable, type TableWords } from './table-words.ts'

export interface PlacedTable {
  readonly table: Table
  readonly on: SheetReader
  readonly sheet: number
}
export interface Reach {
  readonly ranges: readonly Range[]
  readonly text: string
  readonly wanders: boolean
  readonly readsNames: boolean
  readonly still: boolean
  readonly asks: readonly BesideCells[]
}
type Spot = CellNode['at']
const deepestNames = 200,
  nowhere: Readonly<Reach> = { ranges: [], text: '', wanders: false, readsNames: false, still: true, asks: [] }
const spanOf = ({ sheet, fromRow, fromColumn, toRow, toColumn }: Range): string =>
  `${sheet}:${fromRow}:${fromColumn}:${toRow}:${toColumn}`
class Followed {
  readonly #names = new Set<NamedFormula>()
  isNew(named: NamedFormula): boolean {
    const before = this.#names.size
    return this.#names.add(named).size > before
  }
}
export class Names {
  readonly #book: Naming
  readonly #cells: Cells
  readonly #programs: Programs
  readonly #means = new Map<string, DefinedName>()
  readonly #read = new Map<DefinedName, NamedFormula>()
  readonly #tables = new Map<string, PlacedTable>()
  readonly #still = new Map<Pattern, Map<number, Reach>>()
  #everything: string | undefined
  constructor(book: WorkbookReader, cells: Cells, programs: Programs) {
    this.#book = book
    this.#cells = cells
    this.#programs = programs
    for (const name of book.names) this.#means.set(`${name.sheet ?? ''}|${name.name.toLowerCase()}`, name)
    for (const [sheet, on] of book.sheets.entries())
      for (const table of on.parts.tables) this.#tables.set(table.name.toLowerCase(), { table, on, sheet })
  }
  get everything(): string {
    return (this.#everything ??= [
      ...[...this.#means].map(([key, { means }]) => `${key} ${means.text}`),
      ...[...this.#tables].map(
        ([key, { table, on }]) =>
          `${key} ${on.id} ${JSON.stringify([table.area, table.headings, table.totals, table.columns.map((c) => c.name)])}`,
      ),
    ].join(';'))
  }
  readonly find = (
    name: string,
    sheet: SheetWords | undefined,
    at: Spot,
  ): NamedFormula | 'no such sheet' | undefined => {
    const found = namedIn(this.#book, { name, sheet }, at.sheetId, (lower, on) =>
      this.#means.get(`${on ?? ''}|${lower}`),
    )
    if (found === undefined || found === 'no such sheet') return found
    const known = this.#read.get(found) ?? this.#programs.named(found)
    this.#read.set(found, known)
    return known
  }
  readonly table = (name: string, at: Spot): PlacedTable | undefined => {
    if (name !== '') return this.#tables.get(name.toLowerCase())
    return [...this.#tables.values()].find(({ sheet, on, table }) => {
      const box = boxOfReference(on, { shape: 'range', area: table.area })
      return (
        sheet === at.sheet &&
        box !== undefined &&
        at.row >= box.fromRow &&
        at.row <= box.toRow &&
        at.column >= box.fromColumn &&
        at.column <= box.toColumn
      )
    })
  }
  #sheetSaid(name: string): number | undefined {
    const on = sheetMeant(this.#book, name)
    return on === undefined ? undefined : this.#cells.numberOf(on.id)
  }
  readonly references = (named: NamedFormula, at: Spot): readonly Value[] =>
    named.moves
      ? named.references.map((r) => this.#programs.reference(r, at.sheet, { down: at.row - 1, right: at.column - 1 }))
      : named.still
  readonly tableRange = (name: string, words: TableWords, at: Spot): Range | ErrorValue => {
    const found = this.table(name, at),
      box =
        found === undefined
          ? undefined
          : tableBox(found.on, found.table, words, found.sheet === at.sheet ? at.row : undefined)
    return found === undefined || box === undefined
      ? failures.reference
      : 'error' in box
        ? box
        : new Range(found.sheet, box.fromRow, box.fromColumn, box.toRow, box.toColumn)
  }
  readonly spotRanges = (text: string, words: SheetWords | undefined, at: Spot): readonly Range[] => {
    const box = readSpot(text)?.box,
      from = words === undefined ? at.sheet : this.#sheetSaid(words.first),
      last = words?.last === undefined ? from : this.#sheetSaid(words.last)
    return box === undefined || from === undefined || last === undefined
      ? []
      : Array.from(
          { length: Math.abs(last - from) + 1 },
          (_, i) => new Range(Math.min(from, last) + i, box.fromRow, box.fromColumn, box.toRow, box.toColumn),
        )
  }
  readonly meaning = (mentions: readonly Mention[], at: Spot): string =>
    this.#reachBelow({ mentions, pointsElsewhere: false, readsNames: false, asks: [] }, at, new Followed(), 0).text
  readonly reach = (pattern: Pattern, at: Spot): Reach => {
    const known = this.#still.get(pattern)?.get(at.sheet)
    if (known !== undefined) return known
    const reach = this.#reachBelow(pattern, at, new Followed(), 0)
    if (!reach.still) return reach
    const bySheet = this.#still.get(pattern) ?? new Map<number, Reach>()
    this.#still.set(pattern, bySheet.set(at.sheet, reach))
    return reach
  }
  #reachBelow(
    {
      mentions,
      pointsElsewhere,
      readsNames,
      asks,
    }: Pick<Pattern, 'mentions' | 'pointsElsewhere' | 'readsNames' | 'asks'>,
    at: Spot,
    seen: Followed,
    deep: number,
  ): Reach {
    const found = mentions.map((m) => this.#reachOf(m, at, seen, deep))
    return {
      ranges: found.flatMap((r) => r.ranges),
      text: found.map((r) => r.text).join(';'),
      wanders: pointsElsewhere || found.some((r) => r.wanders),
      readsNames: readsNames || found.some((r) => r.readsNames),
      still: found.every((r) => r.still),
      asks: [...new Set([...asks, ...found.flatMap((r) => r.asks)])],
    }
  }
  #reachOf(mention: Mention, at: Spot, seen: Followed, deep: number): Reach {
    switch (mention.kind) {
      case 'table':
        return {
          ...reachOver(`table ${mention.table}`, [this.tableRange(mention.table, mention.words, at)]),
          still: false,
        }
      case 'spot':
        return mention.sheet?.book === undefined
          ? reachOver(`spot ${mention.text}`, this.spotRanges(mention.text, mention.sheet, at))
          : nowhere
      case 'name': {
        if (mention.sheet?.book !== undefined || deep > deepestNames) return nowhere
        const named = this.find(mention.name, mention.sheet, at)
        if (named === 'no such sheet') return reachOver(`no sheet for ${mention.name}`, [])
        if (named === undefined)
          return mention.sheet === undefined && this.table(mention.name, at) !== undefined
            ? this.#reachOf({ kind: 'table', table: mention.name, words: wholeTable }, at, seen, deep)
            : reachOver(`no ${mention.name}`, [])
        if (!seen.isNew(named)) return { ...nowhere, text: `again ${mention.name.toLowerCase()}` }
        const own = reachOver(named.text, this.references(named, at)),
          inner = named.pattern === undefined ? nowhere : this.#reachBelow(named.pattern, at, seen, deep + 1)
        return {
          ranges: [...own.ranges, ...inner.ranges],
          text: `${own.text}(${inner.text})`,
          wanders: inner.wanders,
          readsNames: inner.readsNames,
          still: !named.moves && inner.still,
          asks: inner.asks,
        }
      }
    }
  }
}
function reachOver(text: string, values: readonly Value[]): Reach {
  const ranges = rangesIn(values)
  return {
    ranges,
    text: `${text} ${ranges.map(spanOf).join(' ')}`,
    wanders: false,
    readsNames: false,
    still: true,
    asks: [],
  }
}
