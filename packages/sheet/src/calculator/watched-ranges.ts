import type { Range } from '../values/value.ts'
import type { CellNode } from './cell-node.ts'
import { LineRanges, type Ends } from './line-ranges.ts'

const tallBits = 6,
  wideBits = 4,
  mostTiles = 256,
  mostBands = 64,
  columnsInSheet = 16_385
export class WatchedRange {
  readonly range: Range
  readonly #users = new Map<CellNode, number>()
  #seen = 0
  constructor(range: Range) {
    this.range = range
  }
  get users(): Iterable<CellNode> {
    return this.#users.keys()
  }
  readonly add = (user: CellNode): void => {
    this.#users.set(user, (this.#users.get(user) ?? 0) + 1)
  }
  readonly remove = (user: CellNode): void => {
    const times = this.#users.get(user) ?? 0
    if (times > 1) this.#users.set(user, times - 1)
    else this.#users.delete(user)
  }
  firstTime(round: number): boolean {
    const fresh = this.#seen !== round
    this.#seen = round
    return fresh
  }
}
const tileOf = (row: number, column: number): number => (row >> tallBits) * 1_024 + (column >> wideBits)
const holds = ({ range }: WatchedRange, row: number, column: number): boolean =>
  row >= range.fromRow && row <= range.toRow && column >= range.fromColumn && column <= range.toColumn
class Near {
  readonly #all: WatchedRange[] = []
  #left: WatchedRange[] = []
  #round = 0
  add(watched: WatchedRange): void {
    this.#all.push(watched)
    this.#round = 0
  }
  over(row: number, column: number, round: number, take: (watched: WatchedRange) => void): void {
    if (this.#round !== round) {
      this.#left = [...this.#all]
      this.#round = round
    }
    const left = this.#left
    let kept = 0
    for (const watched of left) {
      const isHere = holds(watched, row, column)
      if (isHere && watched.firstTime(round)) take(watched)
      if (!isHere) left[kept++] = watched
    }
    left.length = kept
  }
}
class Bands {
  readonly #lists = new Map<number, Near>()
  readonly at = (place: number): Near | undefined => this.#lists.get(place)
  keep(place: number, watched: WatchedRange): void {
    const near = this.#lists.get(place) ?? new Near()
    near.add(watched)
    this.#lists.set(place, near)
  }
}

const alongRow: Readonly<Ends> = { from: (w) => w.range.fromColumn, to: (w) => w.range.toColumn }
const alongColumn: Readonly<Ends> = { from: (w) => w.range.fromRow, to: (w) => w.range.toRow }
class Lines {
  readonly #ends: Ends
  readonly #lines = new Map<number, LineRanges>()
  readonly at = (line: number): LineRanges | undefined => this.#lines.get(line)
  constructor(ends: Ends) {
    this.#ends = ends
  }
  keep(line: number, watched: WatchedRange): void {
    const known = this.#lines.get(line) ?? new LineRanges(this.#ends)
    known.add(watched)
    this.#lines.set(line, known)
  }
}

export class WatchedRanges {
  readonly #known = new Map<number, Map<number, WatchedRange>>()
  readonly #oneRow = new Lines(alongRow)
  readonly #oneColumn = new Lines(alongColumn)
  readonly #tiles = new Bands()
  readonly #rows = new Bands()
  readonly #columns = new Bands()
  readonly #large = new Near()
  readonly watching = (): readonly WatchedRange[] => [...this.#known.values()].flatMap((ends) => [...ends.values()])
  watch(range: Range): WatchedRange {
    const from = range.fromRow * columnsInSheet + range.fromColumn,
      to = range.toRow * columnsInSheet + range.toColumn
    let ends = this.#known.get(from)
    if (ends === undefined) {
      ends = new Map()
      this.#known.set(from, ends)
    }
    const known = ends.get(to)
    if (known !== undefined) return known
    const watched = new WatchedRange(range)
    ends.set(to, watched)
    this.#place(watched)
    return watched
  }
  #place(watched: WatchedRange): void {
    const { fromRow, fromColumn, toRow, toColumn } = watched.range
    if (fromRow === toRow) {
      this.#oneRow.keep(fromRow, watched)
      return
    }
    if (fromColumn === toColumn) {
      this.#oneColumn.keep(fromColumn, watched)
      return
    }
    const tall = (toRow >> tallBits) - (fromRow >> tallBits) + 1,
      wide = (toColumn >> wideBits) - (fromColumn >> wideBits) + 1
    if (tall * wide <= mostTiles) {
      for (let r = 0; r < tall; r++)
        for (let c = 0; c < wide; c++)
          this.#tiles.keep(tileOf(fromRow + (r << tallBits), fromColumn + (c << wideBits)), watched)
    } else if (tall <= wide && tall <= mostBands) {
      for (let r = 0; r < tall; r++) this.#rows.keep((fromRow >> tallBits) + r, watched)
    } else if (wide <= mostBands) {
      for (let c = 0; c < wide; c++) this.#columns.keep((fromColumn >> wideBits) + c, watched)
    } else this.#large.add(watched)
  }
  over(row: number, column: number, round: number, take: (watched: WatchedRange) => void): void {
    this.#oneRow.at(row)?.over(column, round, take)
    this.#oneColumn.at(column)?.over(row, round, take)
    this.#tiles.at(tileOf(row, column))?.over(row, column, round, take)
    this.#rows.at(row >> tallBits)?.over(row, column, round, take)
    this.#columns.at(column >> wideBits)?.over(row, column, round, take)
    this.#large.over(row, column, round, take)
  }
}
