import type { Range } from '../values/value.ts'
import type { CellNode } from './cell-node.ts'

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
class Bands {
  readonly #lists = new Map<number, WatchedRange[]>()
  readonly at = (place: number): readonly WatchedRange[] => this.#lists.get(place) ?? []
  keep(place: number, watched: WatchedRange): void {
    const list = this.#lists.get(place)
    if (list === undefined) this.#lists.set(place, [watched])
    else list.push(watched)
  }
}

export class WatchedRanges {
  readonly #known = new Map<number, Map<number, WatchedRange>>()
  readonly #tiles = new Bands()
  readonly #rows = new Bands()
  readonly #columns = new Bands()
  readonly #large: WatchedRange[] = []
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
    } else this.#large.push(watched)
  }
  over(row: number, column: number, round: number, take: (watched: WatchedRange) => void): void {
    const visit = (list: readonly WatchedRange[]): void => {
      for (const w of list) {
        const { range } = w
        if (
          row >= range.fromRow &&
          row <= range.toRow &&
          column >= range.fromColumn &&
          column <= range.toColumn &&
          w.firstTime(round)
        )
          take(w)
      }
    }
    visit(this.#tiles.at(tileOf(row, column)))
    visit(this.#rows.at(row >> tallBits))
    visit(this.#columns.at(column >> wideBits))
    if (this.#large.length > 0) visit(this.#large)
  }
}
