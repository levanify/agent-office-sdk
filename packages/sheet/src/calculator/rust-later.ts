import type { Scalar } from '../model/cell.ts'
import { Block } from '../values/value.ts'
import type { LendingRoom } from './lent-functions.ts'
import type { CellAt } from './rust-answers.ts'
import type { RustExports } from './rust-module.ts'

const wordsEach = 2,
  bytesEach = 8

export class LaterCells {
  readonly #engine: RustExports
  readonly #at: number
  readonly #room: LendingRoom
  constructor(engine: RustExports, at: number, room: LendingRoom) {
    this.#engine = engine
    this.#at = at
    this.#room = room
  }
  #isOn = false
  get isOn(): boolean {
    return this.#isOn
  }
  readonly putOffLists = (isOn: boolean): void => {
    this.#isOn = isOn
    this.#engine.put_off_lists(this.#at, Number(isOn))
  }
  readonly takeUpCarried = (): void => void this.#engine.take_up_carried(this.#at)
  readonly dropCarried = (): void => void this.#engine.drop_carried(this.#at)
  readonly has = ({ sheet, row, column }: CellAt): boolean => this.#engine.is_later(this.#at, sheet, row, column) !== 0
  readonly isCarried = ({ sheet, row, column }: CellAt): boolean =>
    this.#engine.is_carried(this.#at, sheet, row, column) !== 0
  get reads(): number {
    return this.#engine.later_reads(this.#at)
  }
  readonly offered = ({ sheet, row, column }: CellAt): Block | undefined => {
    const rows = this.#engine.offered(this.#at, sheet, row, column)
    if (rows === 0) return undefined
    const columns = this.#room.words(1).getUint32(0, true),
      count = rows * columns,
      shared = this.#room.words(1 + count * wordsEach),
      cells = new DataView(shared.buffer.slice(shared.byteOffset, shared.byteOffset + shared.byteLength)),
      values: Scalar[] = []
    for (let i = 0; i < count; i++) {
      const at = (1 + i * wordsEach) * bytesEach,
        tag = cells.getUint32(at, true)
      values.push(
        tag === 1
          ? cells.getFloat64(at + bytesEach, true)
          : this.#room.valueOf(tag, cells.getUint32(at + bytesEach, true)),
      )
    }
    return new Block(rows, columns, values)
  }
  get count(): number {
    return this.#engine.later_count(this.#at)
  }
}
