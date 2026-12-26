import type { CellReply } from '@office/core'
import type { BesideCells } from '../model/beside-cells.ts'
import type { Result, Scalar } from '../model/cell.ts'
import type { FormulaShape } from '../model/formula-shape.ts'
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
  readonly readsNames: boolean
}
export interface Program {
  readonly pattern: Pattern | undefined
  readonly shape: FormulaShape | undefined
  readonly given: readonly Value[] | undefined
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
export type Place = Omit<Spot, 'sheet' | 'sheetId'>
export interface Home {
  readonly number: number
  readonly id: SheetId
  readonly lines: SheetLines | undefined
}

const kinds: readonly Kind[] = ['typed', 'plain', 'block', 'spilling', 'shown', 'data table'],
  states: readonly State[] = ['none', 'calculated', 'saved', 'may_be_old', 'out_of_date', 'missing'],
  allSteps: readonly Step[] = [steps.waiting, steps.working, steps.joined, steps.done]
const lastUsable = 2,
  stateFrom = 3,
  stepFrom = 6,
  low3 = 7,
  low2 = 3,
  reliesBit = 256,
  loopedBit = 512,
  neededBit = 1_024,
  skippedBit = 2_048

export class CellNode implements Spot {
  readonly id: number
  readonly row: number
  readonly column: number
  readonly rowKey: RowKey
  readonly columnKey: ColumnKey
  readonly #home: Home
  #value: Scalar
  #marks: number = steps.done << stepFrom
  #order: number = 0
  #low: number = 0
  #round: number = 0
  #rank: number = 0
  #owner: CellNode | undefined = undefined
  #users: CellNode[] | undefined = undefined
  #program: Program | undefined = undefined
  #iteration: CellReply['iteration'] = undefined
  #watching: Set<WatchedRange> | undefined = undefined
  constructor(home: Home, { id, row, column, rowKey, columnKey }: Place, value: Scalar = null) {
    this.id = id
    this.row = row
    this.column = column
    this.rowKey = rowKey
    this.columnKey = columnKey
    this.#home = home
    this.#value = value
  }
  get at(): Spot {
    return this
  }
  get sheet(): number {
    return this.#home.number
  }
  get sheetId(): SheetId {
    return this.#home.id
  }
  get value(): Scalar {
    return this.#value
  }
  set value(next: Scalar) {
    if (this.#value !== next) {
      this.#value = next
      this.#home.lines?.note(this)
    }
  }
  #mark(from: number, mask: number, next: number): void {
    const marks = (this.#marks & ~(mask << from)) | (next << from)
    if (marks !== this.#marks) {
      this.#marks = marks
      this.#home.lines?.note(this)
    }
  }
  get kind(): Kind {
    return kinds[this.#marks & low3] ?? 'typed'
  }
  set kind(next: Kind) {
    this.#mark(0, low3, kinds.indexOf(next))
  }
  get state(): State {
    return states[(this.#marks >> stateFrom) & low3] ?? 'none'
  }
  set state(next: State) {
    this.#mark(stateFrom, low3, states.indexOf(next))
  }
  get step(): Step {
    return allSteps[(this.#marks >> stepFrom) & low2] ?? steps.done
  }
  set step(next: Step) {
    this.#mark(stepFrom, low2, next)
  }
  get relies(): boolean {
    return (this.#marks & reliesBit) !== 0
  }
  set relies(next: boolean) {
    this.#mark(8, 1, Number(next))
  }
  get looped(): boolean {
    return (this.#marks & loopedBit) !== 0
  }
  set looped(next: boolean) {
    this.#marks = next ? this.#marks | loopedBit : this.#marks & ~loopedBit
  }
  get needed(): boolean {
    return (this.#marks & neededBit) !== 0
  }
  set needed(next: boolean) {
    this.#marks = next ? this.#marks | neededBit : this.#marks & ~neededBit
  }
  get skipped(): boolean {
    return (this.#marks & skippedBit) !== 0
  }
  set skipped(next: boolean) {
    this.#marks = next ? this.#marks | skippedBit : this.#marks & ~skippedBit
  }
  get rank(): number {
    return this.#rank
  }
  set rank(next: number) {
    this.#rank = next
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
  get iteration(): CellReply['iteration'] {
    return this.#iteration
  }
  set iteration(report: CellReply['iteration']) {
    this.#iteration = report
  }
  get program(): Program | undefined {
    return this.#program
  }
  set program(next: Program | undefined) {
    this.#program = next
  }
  get name(): string {
    return `${this.sheetId}/${this.rowKey}/${this.columnKey}`
  }
  get usable(): boolean {
    return ((this.#marks >> stateFrom) & low3) <= lastUsable
  }
  get settled(): boolean {
    return this.kind === 'typed' || (this.step === steps.done && this.usable && !this.relies)
  }
  get calculates(): boolean {
    return (this.#marks & low3) !== 0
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
  dropUsers(gone: ReadonlySet<CellNode>): void {
    if (gone.size > 0) this.#users = this.#users?.filter((u) => !gone.has(u))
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

const eachCell = 4,
  eachBracket = 2
export const weightOf = ({ program }: CellNode): number => eachCell + eachBracket * (program?.pattern?.depth ?? 0)
export const kindBefore = (node: CellNode): Kind => (node.owner?.kind === 'data table' ? 'data table' : node.kind)
