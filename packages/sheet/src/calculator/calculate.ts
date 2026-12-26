import {
  Amount,
  UserText,
  atOnce,
  neverOver,
  someAtOnce,
  startedLater,
  type IsOver,
  type SettleContext,
  type Start,
  type Steps,
} from '@office/core'
import { kindsBesideCells } from '../model/beside-cells.ts'
import type { Scalar } from '../model/cell.ts'
import type { Workbook } from '../model/open-workbook.ts'
import type { OfferedResult, Touched, WorkbookReader } from '../model/workbook.ts'
import { isFailure } from '../values/value.ts'
import { agree, sameScalar, tellsOfAge } from './agreeing.ts'
import { kindBefore, type CellNode } from './cell-node.ts'
import { load, type LineReading } from './cells.ts'
import { Evaluation } from './evaluation.ts'
import {
  differs,
  joinedMoves,
  placeOf,
  ResultWriter,
  type Difference,
  type MovedMoment,
  type MovedResult,
  type PlacedCell,
  type StartingValue,
} from './moved-results.ts'
import { RestingOnVendors } from './resting-on-vendors.ts'
import { editedByRust } from './rust-editing.ts'
import { Rounds } from './rounds.ts'
import { ownPlace } from './tells-the-place.ts'
import { momentIn, momentSaid, type Moment } from './today.ts'
import { hasNamedVendor } from './vendor-functions.ts'
import { Workings } from './workings.ts'

export type { Difference, MovedMoment, MovedResult, PlacedCell, Spilled, StartingValue } from './moved-results.ts'
export interface Request extends Omit<SettleContext, 'atMost'> {
  readonly atMost?: number | undefined
  readonly touched: Touched
}
const words = (text: string): UserText => UserText.parse(text)

export class Calculator {
  readonly #book: Workbook
  readonly #evaluation: Evaluation
  readonly #differences: Difference[] = []
  readonly #differing = new Set<CellNode>()
  #doubted = false
  readonly #readsLines: LineReading
  #workings: Workings
  #behind: readonly PlacedCell[] = []
  #unsure: readonly PlacedCell[] = []
  #starts: readonly StartingValue[] = []
  readonly #uncertainBefore = new Map<CellNode, Scalar>()
  #restart = false
  #worked = 0
  #editedByRust: number | undefined
  #backTo: UserText | undefined
  readonly #rounds: Rounds
  readonly #writer: ResultWriter
  readonly #hadSlept = new Set<CellNode>()
  readonly #resting = new RestingOnVendors()
  readonly seek: Rounds['seek']
  readonly suppose: Rounds['suppose']
  constructor(book: Workbook, readsLines: LineReading = 'from an index', start: Start = atOnce, isOver = neverOver) {
    this.#book = book
    this.#readsLines = readsLines
    this.#evaluation = new Evaluation(book.calculation)
    const linking: Steps<void>[] = []
    this.#workings = new Workings(book, this.#evaluation, readsLines, undefined, (steps) => void linking.push(steps))
    const now = (): Workings => this.#workings
    this.#rounds = new Rounds(book, this.#evaluation, now, () => this.workings)
    this.#writer = new ResultWriter(book, this.#evaluation, now)
    this.seek = this.#rounds.seek
    this.suppose = this.#rounds.suppose
    start(this.#open(linking, isOver))
  }
  get workings(): Workings {
    this.#catchUp()
    return this.#workings
  }
  get doubted(): boolean {
    return this.#doubted
  }
  get unfinished(): boolean {
    return this.#evaluation.unfinished
  }
  get worked(): number {
    return this.#worked
  }
  get settled(): boolean {
    return this.#book.settled
  }
  readonly differences = (): readonly Difference[] => this.#differences
  readonly loops = (): readonly PlacedCell[] => [...this.#evaluation.loops].map(placeOf)
  readonly onlyExcel = (): readonly PlacedCell[] => [...this.#evaluation.onlyExcelCells].map(placeOf)
  readonly vendorsUnder = (cell: PlacedCell): readonly string[] => {
    const node = this.#workings.cells.placed(cell)
    return node === undefined ? [] : this.#resting.under(node, this.#workings, this.#evaluation)
  }
  readonly fallBehind = (
    touched: Touched,
    cells: readonly PlacedCell[],
    unsure: readonly PlacedCell[],
    spilled: boolean,
  ): void => {
    for (const one of touched.offered)
      if (one.value === undefined || one.reads !== undefined) this.#evaluation.offer(one)
    this.#unsure = [...this.#unsure, ...unsure]
    this.#behind = [...this.#behind, ...touched.cells, ...cells]
    this.#wakeChanged(this.#behind)
    if (touched.everything || touched.moved.has('names') || spilled) this.#restart = true
  }
  readonly readAhead = (): void => {
    if (!this.settled) this.fallBehind(this.#book.touched, [], [], false)
  }
  readonly startFrom = (
    values: readonly StartingValue[],
    moment: MovedMoment | undefined,
    uncertain: readonly StartingValue[],
  ): void => {
    for (const cell of uncertain) {
      const node = this.#workings.cells.placed(cell)
      if (node !== undefined) this.#uncertainBefore.set(node, cell.value)
    }
    this.#starts = [...this.#starts, ...values]
    if (
      moment !== undefined &&
      moment.to !== null &&
      moment.from === (this.#backTo ?? this.#book.calculation.moment ?? null)
    )
      this.#backTo = moment.to
  }

  readonly recalculate = (request: Request): readonly MovedResult[] => {
    const { day, moment: known } = this.#book.calculation,
      moment = request.fresh === 'no' ? (this.#backTo ?? known ?? words(request.now)) : words(request.now)
    this.#backTo = undefined
    const moved = this.#recalculated(request, momentIn(day ?? moment, this.#book.calculation.date1904))
    this.#worked = this.#editedByRust ?? this.#evaluation.before.size
    this.#editedByRust = undefined
    this.#uncertainBefore.clear()
    this.#evaluation.recall(new Map())
    this.#book.putMoment(
      day === undefined && (this.#workings.desk.asking('day').size > 0 || this.#workings.standing.askedInTrials('day'))
        ? moment
        : undefined,
    )
    return moved
  }
  readonly #recalculated = ({ touched, fresh, atMost }: Request, day: Moment | undefined): readonly MovedResult[] => {
    this.#evaluation.workAtMost(atMost)
    const dayMoved = day?.serial !== this.#workings.desk.moment?.serial
    this.#workings.desk.moment = day
    if (fresh === 'random') {
      this.#book.putCalculation({ ...this.#book.calculation, random: Amount.parse(this.#book.calculation.random + 1) })
      this.#book.takeTouched()
      return this.#rebuild(touched.cells.length === 0, true)
    }
    for (const one of touched.offered) this.#evaluation.offer(one)
    if (touched.everything || this.#restart) return this.#rebuild(touched.cells.length === 0)
    const kinds = kindsBesideCells.filter(
        (kind) => kind !== 'names' && (touched.moved.has(kind) || (kind === 'day' && dayMoved)),
      ),
      asking = kinds.flatMap(this.#workings.asking)
    const seeds = this.#replaced(touched.cells)
    for (const cell of touched.offered) {
      const node = this.#workings.cells.placed(cell)
      if (node !== undefined) seeds.add(node)
    }
    for (const node of this.#changedMeanwhile(touched.cells))
      for (const near of [node, ...this.#workings.spills.needing(node)]) seeds.add(near)
    const quiet = this.#quietly()
    for (const node of this.#differing) if (node.kind === 'spilling') seeds.add(node)
    if (touched.moved.has('names')) for (const node of this.#workings.readNamesAgain()) seeds.add(node)
    for (const node of asking) if (node.calculates) seeds.add(node)
    for (const node of quiet)
      if (
        (kinds.includes('day') && this.#book.calculation.moment !== undefined) ||
        this.#workings.standing.declared(node).some((kind) => kinds.includes(kind))
      )
        seeds.add(node)
    if (seeds.size > 0) for (const node of this.#workings.standing.unsureNow()) seeds.add(node)
    const starts = this.#startingValues()
    for (const [node, value] of starts)
      if (this.#evaluation.loops.has(node) && isFailure(node.value) && !isFailure(value)) seeds.add(node)
    if (seeds.size === 0 && quiet.size === 0 && this.#differing.size === 0) return []
    const isPlain =
      quiet.size === 0 &&
      starts.size === 0 &&
      this.#uncertainBefore.size === 0 &&
      this.#unsure.length === 0 &&
      !touched.moved.has('names')
    return (
      (isPlain ? this.#throughRust(seeds) : undefined) ??
      this.#incrementally(seeds, quiet, starts, touched.moved.has('names') && touched.cells.length === 0)
    )
  }
  blockedSize(cell: PlacedCell): { readonly rows: number; readonly columns: number } | undefined {
    const node = this.workings.cells.placed(cell)
    const blocked = node === undefined ? undefined : this.#evaluation.crampedOf(node)
    return blocked === undefined ? undefined : { rows: blocked.rows, columns: blocked.columns }
  }
  readonly savedAnswer = (cell: PlacedCell): Pick<OfferedResult, 'value' | 'reads'> | undefined => {
    const node = this.#workings.cells.placed(cell)
    return node && this.#evaluation.savedAnswer(node)
  }
  #startingValues(): ReadonlyMap<CellNode, Scalar> {
    const starts = this.#book.calculation.loops ? this.#starts : []
    this.#starts = []
    return new Map(
      starts.flatMap((cell) => {
        const node = this.#workings.cells.placed(cell)
        return node?.calculates === true ? [[node, cell.value]] : []
      }),
    )
  }
  #catchUp(): void {
    this.#workings.desk.moment = momentSaid(this.#book.calculation) ?? this.#workings.desk.moment
    if (this.#restart) this.#rebuild(true)
    else if (this.#behind.length > 0) this.#incrementally(new Set(), this.#quietly())
  }
  #quietly(): Set<CellNode> {
    const behind = this.#behind
    this.#behind = []
    return this.#replaced(behind)
  }
  #changedMeanwhile(now: readonly PlacedCell[]): readonly CellNode[] {
    if (this.#behind.length === 0) return []
    const { cells } = this.#workings,
      touched = new Set(now.map((cell) => cells.placed(cell)))
    return this.#behind.flatMap((cell) => cells.placed(cell) ?? []).filter((node) => touched.has(node))
  }
  #wakeChanged(cells: readonly PlacedCell[]): void {
    const { cells: all } = this.#workings
    if (all.rust === undefined) return
    for (const cell of cells.filter(all.isAsleep)) {
      const node = all.placed(cell)
      if (node !== undefined) this.#hadSlept.add(node)
    }
  }
  #replaced(cells: readonly PlacedCell[]): Set<CellNode> {
    this.#wakeChanged(cells)
    const { cells: all, spills } = this.#workings,
      seeds = new Set<CellNode>()
    for (const { sheet, row, column } of cells) {
      const node = all.keyed(sheet, row, column, true)
      if (node === undefined) continue
      const { changed, freed } = this.#workings.replace(node, this.#hadSlept.delete(node))
      for (const follower of freed) for (const near of [follower, ...spills.needing(follower)]) seeds.add(near)
      if (!changed) continue
      seeds.add(node)
      for (const owner of spills.needing(node)) seeds.add(owner)
    }
    return seeds
  }
  *#open(linking: readonly Steps<void>[], isOver: IsOver): Steps<void> {
    for (const steps of linking) yield* steps
    this.#evaluation.workAtMost()
    const { calculation, originalDoubt } = this.#book,
      { desk, cells } = this.#workings
    desk.moment = momentSaid(calculation)
    yield* this.#rounds.opening(this.#workings.calculating, isOver)
    const { before } = this.#evaluation,
      all = this.#workings.calculating,
      ours = ownPlace(this.#book, this.#workings, all, {
        again: (nodes) => {
          this.#rounds.evaluate('opening', nodes, true)
        },
        write: (node) => void this.#writer.write(node, true),
      })
    yield
    yield* someAtOnce(before, ([node, was]) => {
      if (ours.has(node) || !differs(node, was)) return
      this.#differing.add(node)
      if (was.state !== 'none' && was.state !== 'missing' && !this.#evaluation.loops.has(node))
        this.#differences.push({ ...placeOf(node), saved: was.value, calculated: node.value })
    })
    yield* someAtOnce(all, (node) => {
      if (
        node.kind === 'spilling' &&
        !this.#workings.spills.fits(node) &&
        node.usable &&
        !this.#evaluation.onlyExcelCells.has(node)
      )
        this.#differing.add(node)
    })
    const doubted = originalDoubt !== undefined || calculation.mode === 'manual' || this.#differences.some(tellsOfAge)
    if (doubted) this.#doubt()
    const known = this.#workings.calculating
    yield* someAtOnce(known, (node) => {
      if (!this.#differing.has(node)) this.#writer.settleQuietly(node)
    })
    cells.eachAsleep(this.#writer.confirm)
    yield
    this.#evaluation.remember(known)
    this.#evaluation.rememberDraws(desk.asking('draws'))
    this.#evaluation.recall(new Map())
    this.#doubted = doubted
  }
  #doubt(): void {
    const again: CellNode[] = [],
      unknown = [...this.#evaluation.onlyExcelCells].filter(
        (n) => n.state === 'saved' && !hasNamedVendor(this.#workings.cells.cellOf(n)?.formula),
      )
    if (unknown.length === 0) return
    this.#workings.ripple.from(unknown, (node) => {
      if (!node.calculates) return
      load(node, this.#workings.cells.cellOf(node))
      again.push(node)
    })
    for (const node of again) node.kind = kindBefore(node)
    for (const node of unknown) node.state = 'may_be_old'
    this.#rounds.evaluate('opening', again, true)
    for (const node of again) if (!node.usable) this.#differing.delete(node)
  }
  #rebuild(onlyMoved: boolean, draws = false): readonly MovedResult[] {
    const reliant = new Set(this.#workings.cells.all.filter((n) => n.relies).map((n) => n.name))
    this.#behind = []
    this.#unsure = []
    this.#restart = false
    this.#differing.clear()
    this.#workings = new Workings(this.#book, this.#evaluation, this.#readsLines, this.#workings.desk)
    const { calculating, orphans } = this.#workings
    for (const node of calculating) if (reliant.has(node.name)) node.relies = true
    this.#evaluation.starts = this.#startingValues()
    this.#rounds.evaluate('rebuilding', calculating, onlyMoved, { draws })
    this.#evaluation.starts = new Map()
    this.#rounds.workTables('rebuilding', calculating, draws)
    return this.#writer.written(orphans, (was, node) => was.state === node.state && agree(was.value, node.value))
  }
  #throughRust(seeds: Set<CellNode>): readonly MovedResult[] | undefined {
    const { rust } = this.#workings.cells
    if (rust === undefined || seeds.size === 0) return undefined
    const edited = editedByRust(rust, this.#workings, this.#evaluation, seeds, this.#book.calculation)
    if ('left' in edited) {
      for (const node of edited.left) seeds.add(node)
      return undefined
    }
    const others = new Set([...seeds, ...this.#differing, ...edited.written])
    this.#differing.clear()
    const moved = this.#writer.writtenByRust(edited.changed, others)
    if (edited.tables.size === 0) {
      this.#editedByRust = edited.worked
      return moved
    }
    const after = this.#incrementally(edited.tables, new Set())
    this.#editedByRust = edited.worked + this.#evaluation.before.size
    return joinedMoves(moved, after)
  }
  #tellRust(nodes: Iterable<CellNode>): void {
    const { rust } = this.#workings.cells
    if (rust !== undefined) for (const node of nodes) rust.putAwake(node)
  }
  #incrementally(
    seeds: ReadonlySet<CellNode>,
    quiet: ReadonlySet<CellNode>,
    starts: ReadonlyMap<CellNode, Scalar> = new Map(),
    quietLoops = false,
  ): readonly MovedResult[] {
    const { ripple } = this.#workings,
      reached: CellNode[] = [],
      silent = new Set<CellNode>(),
      differing = new Set(this.#differing)
    const { loops } = this.#evaluation,
      unsure = new Set(this.#unsure.flatMap((cell) => this.#workings.cells.placed(cell) ?? [])),
      certain = (node: CellNode): boolean => silent.has(node) && (!unsure.has(node) || loops.has(node))
    this.#differing.clear()
    this.#unsure = []
    ripple.from(seeds, (node) => void reached.push(node))
    const plain = quiet.size === 0 && starts.size === 0 && this.#uncertainBefore.size === 0,
      real = new Set(plain ? [] : reached)
    ripple.from(quiet, (node) => (real.has(node) ? undefined : void silent.add(node)))
    const nodes = [...reached, ...silent].filter((n) => n.calculates)
    this.#workings.reads.begin(new Set(reached.filter((n) => !n.calculates)))
    this.#rounds.keepTables(nodes, silent)
    this.#evaluation.starts = starts
    this.#rounds.evaluate('editing', nodes, quietLoops, plain ? { seeds } : {})
    this.#evaluation.starts = new Map()
    if (silent.size > 0 && seeds.size > 0)
      ripple.from(
        [...seeds, ...[...silent].filter((n) => n.kind === 'shown' && n.owner !== undefined && real.has(n.owner))],
        (node) => {
          if (silent.delete(node) && node.kind === 'data table') this.#rounds.reopen(node.owner ?? node)
          if (!real.has(node)) {
            real.add(node)
            reached.push(node)
          }
        },
      )
    this.#rounds.workTables('editing', reached, false)
    for (const [node, was] of this.#evaluation.before)
      if (
        certain(node) &&
        (!agree(was.value, node.value) || (was.state === 'calculated' && node.state !== 'calculated'))
      ) {
        node.value = was.value
        node.state = was.state
      }
    for (const [node, value] of this.#uncertainBefore) {
      if (real.has(node) && node.state === 'out_of_date' && sameScalar(node.value, value)) {
        node.state = 'may_be_old'
        this.#evaluation.remember([node])
      }
    }
    this.#evaluation.remember([...silent].filter((n) => n.calculates))
    const told = new Set([...seeds, ...quiet, ...this.#evaluation.before.keys()])
    const moved = this.#writer.written(
      [...seeds, ...differing],
      (was, node) =>
        certain(node) ||
        (!differing.has(node) &&
          was.state === node.state &&
          (quiet.has(node) ? agree : sameScalar)(was.value, node.value)),
    )
    this.#tellRust(told)
    return moved
  }
}
export function calculatorOf(book: WorkbookReader): Calculator | undefined {
  return book.calculator instanceof Calculator ? book.calculator : undefined
}
export const startCalculating = (book: Workbook): Calculator => atOnce(startingToCalculate(book))
export function* startingToCalculate(book: Workbook, isOver = neverOver): Steps<Calculator> {
  const here = calculatorOf(book)
  if (here !== undefined) return here
  const made = yield* startedLater((start) => new Calculator(book, undefined, start, isOver))
  book.takeTouched()
  book.calculateWith(made)
  return made
}
