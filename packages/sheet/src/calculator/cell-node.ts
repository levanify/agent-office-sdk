import type { CellReply } from '@office/core'
import type { BesideCells } from '../model/beside-cells.ts'
import type { Result, Scalar } from '../model/cell.ts'
import type { ColumnKey, RowKey, SheetId } from '../model/ids.ts'
import type { Value } from '../values/value.ts'
import type { Run } from './call.ts'
import type { Mention } from './mentions.ts'
import type { SheetLines } from './sheet-lines.ts'
import type { WatchedRange } from './watched-ranges.ts'

export type Kind = 'typed' | 'plain' | 'block' | 'spilling' | 'shown' | 'data table'
export type State = Result['state'] | 'none'
export const steps = { waiting: 0, working: 1, joined: 2, done: 3 } as const
export type Step = (typeof steps)[keyof typeof steps]
export interface Pattern {
  readonly run: Run
  readonly lookups: readonly Run[]
  readonly words: boolean
  readonly depth: number
  readonly asks: readonly BesideCells[]
  readonly mentions: readonly Mention[]
  readonly pointsElsewhere: boolean
}
export interface Program {
  readonly pattern: Pattern | undefined
  readonly references: readonly Value[]
  readonly text: string
}
export interface Spot {
  readonly id: number
  readonly sheet: number
  readonly row: number
  readonly column: number
  readonly sheetId: SheetId
  readonly rowKey: RowKey
  readonly columnKey: ColumnKey
}

export class CellNode {
  readonly at: Spot
  readonly #lines: SheetLines | undefined
  #value: Scalar = null
  #kind: Kind = 'typed'
  #state: State = 'none'
  #step: Step = steps.done
  #order: number = 0
  #low: number = 0
  #relies: boolean = false
  #looped: boolean = false
  #iteration: CellReply['iteration']
  get iteration(): CellReply['iteration'] {
    return this.#iteration
  }
  set iteration(report: CellReply['iteration']) {
    this.#iteration = report
  }
  #round: number = 0
  #owner: CellNode | undefined = undefined
  #program: Program | undefined = undefined
  #users: CellNode[] | undefined
  #watching: Set<WatchedRange> | undefined
  constructor(at: Spot, lines?: SheetLines) {
    this.at = at
    this.#lines = lines
  }
  get value(): Scalar {
    return this.#value
  }
  set value(next: Scalar) {
    if (this.#value !== next) {
      this.#value = next
      this.#lines?.note(this)
    }
  }
  get kind(): Kind {
    return this.#kind
  }
  set kind(next: Kind) {
    if (this.#kind !== next) {
      this.#kind = next
      this.#lines?.note(this)
    }
  }
  get state(): State {
    return this.#state
  }
  set state(next: State) {
    if (this.#state !== next) {
      this.#state = next
      this.#lines?.note(this)
    }
  }
  get step(): Step {
    return this.#step
  }
  set step(next: Step) {
    if (this.#step !== next) {
      this.#step = next
      this.#lines?.note(this)
    }
  }
  get order(): number {
    return this.#order
  }
  set order(next: number) {
    this.#order = next
  }
  get low(): number {
    return this.#low
  }
  set low(next: number) {
    this.#low = next
  }
  get relies(): boolean {
    return this.#relies
  }
  set relies(next: boolean) {
    if (this.#relies !== next) {
      this.#relies = next
      this.#lines?.note(this)
    }
  }
  get looped(): boolean {
    return this.#looped
  }
  set looped(next: boolean) {
    this.#looped = next
  }
  get round(): number {
    return this.#round
  }
  set round(next: number) {
    this.#round = next
  }
  get owner(): CellNode | undefined {
    return this.#owner
  }
  set owner(next: CellNode | undefined) {
    this.#owner = next
  }
  get program(): Program | undefined {
    return this.#program
  }
  set program(next: Program | undefined) {
    this.#program = next
  }
  get name(): string {
    return `${this.at.sheetId}/${this.at.rowKey}/${this.at.columnKey}`
  }
  get usable(): boolean {
    return this.#state === 'calculated' || this.#state === 'saved' || this.#state === 'none'
  }
  get settled(): boolean {
    return this.#kind === 'typed' || (this.#step === steps.done && this.usable && !this.#relies)
  }
  get calculates(): boolean {
    return this.#kind !== 'typed'
  }
  get users(): readonly CellNode[] {
    return this.#users ?? []
  }
  get watching(): ReadonlySet<WatchedRange> | undefined {
    return this.#watching
  }
  addUser(user: CellNode): void {
    if (this.#users === undefined) this.#users = [user]
    else this.#users.push(user)
  }
  dropUser(user: CellNode): void {
    this.#users = this.#users?.filter((u) => u !== user)
  }
  watch(range: WatchedRange): void {
    this.#watching ??= new Set()
    if (this.#watching.has(range)) return
    this.#watching.add(range)
    range.add(this)
  }
  unwatch(): void {
    for (const range of this.#watching ?? []) range.remove(this)
    this.#watching = undefined
  }
}
export function resultOf({ state, value }: Pick<CellNode, 'state' | 'value'>): Result | undefined {
  switch (state) {
    case 'none':
      return undefined
    case 'missing':
      return { state }
    case 'calculated':
    case 'saved':
      return { state, value }
    case 'may_be_old':
    case 'out_of_date':
      return { state, lastKnown: value }
  }
}
