import { Schema } from 'effect'
import {
  Amount,
  UserText,
  atOnce,
  neverOver,
  someAtOnce,
  startedLater,
  type IsOver,
  type Start,
  type Steps,
} from '@office/core'
import { kindsBesideCells } from '../model/beside-cells.ts'
import type { Scalar } from '../model/cell.ts'
import type { Workbook } from '../model/open-workbook.ts'
import type { OfferedResult, Touched, WorkbookReader } from '../model/workbook.ts'
import { isFailure } from '../values/value.ts'
import { agree, sameScalar, tellsOfAge } from './agreeing.ts'
import type { CellNode } from './cell-node.ts'
import type { LineReading } from './cells.ts'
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
import type { Request } from './request.ts'
import { RestingOnVendors } from './resting-on-vendors.ts'
import { cellsInDoubt, hasNoRoom } from './in-doubt.ts'
import { rebuilt, startingNodes, tellRust, uncertainIn } from './rebuilding.ts'
import { keepCertain, keepUncertain, placedValues } from './keeping-values.ts'
import { Replacing } from './replacing.ts'
import { editedByRust, type NotEdited } from './rust-editing.ts'
import type { RustModule } from './rust-module.ts'
import { Rounds } from './rounds.ts'
import { ownPlace } from './tells-the-place.ts'
import { momentIn, momentSaid, type Moment } from './today.ts'
import { openedCalmly, UsualInstead } from './usual-instead.ts'
import { Workings } from './workings.ts'

export type { Request } from './request.ts'
export type { Difference, MovedMoment, MovedResult, PlacedCell, Spilled, StartingValue } from './moved-results.ts'
const words = (text: string): UserText => Schema.decodeUnknownSync(UserText)(text)

const mostWoken = 20_000
export class Calculator {
  readonly #book: Workbook
  readonly #evaluation: Evaluation
  readonly #differences: Difference[] = []
  readonly #differing = new Set<CellNode>()
  #doubted = false
  readonly #readsLines: LineReading
  readonly #engine: UsualInstead
  #workings: Workings
  #unsure: readonly PlacedCell[] = []
  #starts: readonly StartingValue[] = []
  readonly #uncertainBefore = new Map<CellNode, Scalar>()
  #restart = false
  #worked = 0
  #editedByRust: number | undefined
  #backTo: UserText | undefined
  readonly #rounds: Rounds
  readonly #writer: ResultWriter
  readonly #replacing = new Replacing(() => this.#workings)
  readonly #resting = new RestingOnVendors()
  readonly seek: Rounds['seek']
  readonly suppose: Rounds['suppose']
  constructor(
    book: Workbook,
    readsLines: LineReading = 'from an index',
    start: Start = atOnce,
    isOver = neverOver,
    engine?: RustModule,
  ) {
    this.#book = book
    this.#readsLines = readsLines
    this.#engine = new UsualInstead(engine)
    this.#evaluation = new Evaluation(book.calculation)
    const linking: Steps<void>[] = [],
      later = (steps: Steps<void>): void => void linking.push(steps)
    this.#workings = new Workings(book, this.#evaluation, readsLines, undefined, later, engine)
    const now = (): Workings => this.#workings
    this.#rounds = new Rounds(book, this.#evaluation, now, () => this.workings)
    this.#writer = new ResultWriter(book, this.#evaluation, now)
    this.seek = (...all) => this.#calmly(() => this.#rounds.seek(...all))
    this.suppose = (...all) => this.#calmly(() => this.#rounds.suppose(...all))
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
    this.#replacing.fallBehind([...touched.cells, ...cells])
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
    for (const [node, value] of placedValues(this.#workings.cells, uncertain)) this.#uncertainBefore.set(node, value)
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
    this.#writer.startNoting()
    const moved = this.#engine.ifItStops(
      () => this.#recalculated(request, momentIn(day ?? moment, this.#book.calculation.date1904)),
      () => joinedMoves(this.#writer.noted, this.#rebuild(false, request.fresh === 'random')),
    )
    this.#writer.startNoting()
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
      this.#book.putCalculation({
        ...this.#book.calculation,
        random: Schema.decodeUnknownSync(Amount)(this.#book.calculation.random + 1),
      })
      this.#book.takeTouched()
      return this.#rebuild(touched.cells.length === 0, true)
    }
    for (const one of touched.offered) this.#evaluation.offer(one)
    if (touched.everything || this.#restart || (touched.moved.has('names') && this.#workings.readNamesAgain()))
      return this.#rebuild(touched.cells.length === 0)
    const kinds = kindsBesideCells.filter(
        (kind) => kind !== 'names' && (touched.moved.has(kind) || (kind === 'day' && dayMoved)),
      ),
      asking = kinds.flatMap(this.#workings.asking)
    const seeds = this.#replacing.seeds(touched.cells)
    for (const cell of touched.offered) {
      const node = this.#workings.cells.placed(cell)
      if (node !== undefined) seeds.add(node)
    }
    for (const node of this.#replacing.changedMeanwhile(touched.cells))
      for (const near of [node, ...this.#workings.spills.needing(node)]) seeds.add(near)
    const quiet = this.#replacing.quietly()
    const lists = [...this.#differing].filter((node) => node.kind === 'spilling')
    for (const node of lists) if (!this.#workings.spills.fits(node)) seeds.add(node)
    if (touched.moved.has('names')) for (const node of this.#workings.usersOfNames()) seeds.add(node)
    for (const node of asking) if (node.calculates) seeds.add(node)
    for (const node of quiet)
      if (
        (kinds.includes('day') && this.#book.calculation.moment !== undefined) ||
        this.#workings.standing.declared(node).some((kind) => kinds.includes(kind))
      )
        seeds.add(node)
    if (seeds.size > 0 || lists.length > 0) for (const node of this.#workings.standing.unsureNow()) seeds.add(node)
    const starts = this.#startingValues()
    for (const [node, value] of starts)
      if (this.#evaluation.loops.has(node) && isFailure(node.value) && !isFailure(value)) seeds.add(node)
    if (seeds.size === 0 && quiet.size === 0 && this.#differing.size === 0) return []
    const namesMoved = touched.moved.has('names'),
      onlyNames = namesMoved && touched.cells.length === 0,
      isPlain = quiet.size === 0 && starts.size === 0 && this.#uncertainBefore.size === 0 && this.#unsure.length === 0,
      isInCircle = namesMoved && [...seeds].some((node) => this.#evaluation.loops.has(node))
    if (!namesMoved || this.#workings.cells.rust === undefined)
      return isPlain && !namesMoved ? this.#edited([...seeds]) : this.#incrementally(seeds, quiet, starts, onlyNames)
    const found = isPlain && !isInCircle ? this.#throughRust(seeds) : { left: [] }
    if (!('left' in found)) return found
    return starts.size === 0 &&
      this.#workings.ripple.within([...seeds, ...quiet, ...found.left], mostWoken) === undefined
      ? this.#rebuild(onlyNames)
      : this.#incrementally(new Set([...seeds, ...found.left]), quiet, starts, onlyNames)
  }
  blockedSize(cell: PlacedCell): { readonly rows: number; readonly columns: number } | undefined {
    const node = this.workings.cells.placed(cell)
    return node && this.#evaluation.crampedOf(node)
  }
  readonly savedAnswer = (cell: PlacedCell): Pick<OfferedResult, 'value' | 'reads'> | undefined => {
    const node = this.#workings.cells.placed(cell)
    return node && this.#evaluation.savedAnswer(node)
  }
  #startingValues(): ReadonlyMap<CellNode, Scalar> {
    const starts = this.#book.calculation.loops ? this.#starts : []
    this.#starts = []
    return startingNodes(this.#workings, starts)
  }
  #calmly<T>(work: () => T): T {
    return this.#engine.ifItStops(work, () => {
      this.#rebuild(true)
      return work()
    })
  }
  #catchUp(): void {
    this.#workings.desk.moment = momentSaid(this.#book.calculation) ?? this.#workings.desk.moment
    if (this.#restart) this.#calmly(() => this.#rebuild(true))
    else if (this.#replacing.isBehind) this.#calmly(() => this.#incrementally(new Set(), this.#replacing.quietly()))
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
      if (hasNoRoom(node, this.#workings, this.#evaluation)) this.#differing.add(node)
    })
    const doubted = originalDoubt !== undefined || calculation.mode === 'manual' || this.#differences.some(tellsOfAge)
    if (doubted) this.#again(cellsInDoubt(this.#workings, this.#evaluation))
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
  #again(doubted: readonly CellNode[]): void {
    if (doubted.length === 0) return
    this.#rounds.evaluate('opening', doubted, true)
    for (const node of doubted) if (!node.usable) this.#differing.delete(node)
  }
  #rebuild(onlyMoved: boolean, draws = false): readonly MovedResult[] {
    const reliant = this.#workings.cells.all.filter((n) => n.relies).map(placeOf)
    this.#replacing.forget()
    this.#unsure = []
    this.#restart = false
    this.#differing.clear()
    this.#workings = new Workings(
      this.#book,
      this.#evaluation,
      this.#readsLines,
      this.#workings.desk,
      atOnce,
      this.#engine.engine,
    )
    this.#evaluation.starts = this.#startingValues()
    const tools = {
        workings: this.#workings,
        evaluation: this.#evaluation,
        rounds: this.#rounds,
        writer: this.#writer,
      },
      { moved, unsettled } = rebuilt(tools, { reliant, onlyMoved, draws })
    if (unsettled.length === 0) return moved
    for (const [node, value] of uncertainIn(this.#workings)) this.#uncertainBefore.set(node, value)
    const after = joinedMoves(moved, this.#edited(unsettled))
    this.#uncertainBefore.clear()
    return after
  }
  #edited(seeds: readonly CellNode[]): readonly MovedResult[] {
    const found = this.#throughRust(new Set(seeds))
    return 'left' in found ? this.#incrementally(new Set([...seeds, ...found.left]), new Set()) : found
  }
  #throughRust(seeds: ReadonlySet<CellNode>): readonly MovedResult[] | NotEdited {
    const { rust } = this.#workings.cells
    if (rust === undefined || seeds.size === 0) return { left: [] }
    const edited = editedByRust(rust, this.#workings, this.#evaluation, seeds, this.#book.calculation)
    if ('left' in edited) return edited
    const moved = this.#writer.writtenByRust(edited.changed, [...seeds, ...this.#differing, ...edited.written])
    this.#differing.clear()
    if (edited.afterwards.size === 0) {
      this.#editedByRust = edited.worked
      return moved
    }
    const after = this.#incrementally(edited.afterwards, new Set())
    this.#editedByRust = edited.worked + this.#evaluation.before.size
    return joinedMoves(moved, after)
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
    keepCertain(this.#evaluation, certain)
    keepUncertain(this.#evaluation, this.#uncertainBefore, real)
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
    tellRust(this.#workings, told)
    return moved
  }
}
export function calculatorOf(book: WorkbookReader): Calculator | undefined {
  return book.calculator instanceof Calculator ? book.calculator : undefined
}
export const startCalculating = (book: Workbook): Calculator => atOnce(startingToCalculate(book))
export function* startingToCalculate(book: Workbook, isOver = neverOver, engine?: RustModule): Steps<Calculator> {
  const here = calculatorOf(book)
  if (here !== undefined) return here
  const made = yield* openedCalmly(engine, (one) =>
    startedLater((start) => new Calculator(book, undefined, start, isOver, one)),
  )
  book.takeTouched()
  book.calculateWith(made)
  return made
}
