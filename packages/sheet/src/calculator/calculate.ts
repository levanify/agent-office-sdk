import { Amount, UserText } from '@office/core'
import { kindsBesideCells } from '../model/beside-cells.ts'
import type { Area, Result, Scalar } from '../model/cell.ts'
import type { ColumnKey, RowKey, SheetId } from '../model/ids.ts'
import type { Workbook } from '../model/open-workbook.ts'
import type { OfferedResult, Touched, WorkbookReader } from '../model/workbook.ts'
import { failures, isFailure } from '../values/value.ts'
import { agree, sameScalar } from './agreeing.ts'
import { resultOf, steps, type CellNode } from './cell-node.ts'
import { load, type LineReading } from './cells.ts'
import { Evaluation, type Before, type Mood } from './evaluation.ts'
import { areaOfBox } from './formula-reference.ts'
import { roomFor } from './room.ts'
import { reachedFrom } from './table-plan.ts'
import { tellingThePlace } from './tells-the-place.ts'
import { Trials } from './trials.ts'
import { momentIn, type Moment } from './today.ts'
import { Workings } from './workings.ts'

export interface PlacedCell { readonly sheet: SheetId; readonly row: RowKey; readonly column: ColumnKey }
export interface StartingValue extends PlacedCell { readonly value: Scalar }
export interface MovedMoment { readonly to: UserText | null; readonly from: UserText | null }
export interface Spilled { readonly from: { readonly row: RowKey; readonly column: ColumnKey } | undefined; readonly area: Area | undefined }
export interface MovedResult extends PlacedCell { readonly before: Result | undefined; readonly after: Result | undefined; readonly spill: { readonly before: Spilled; readonly after: Spilled } | undefined }
export interface Difference extends PlacedCell { readonly saved: Scalar; readonly calculated: Scalar }
export interface Request { readonly touched: Touched; readonly now: string; readonly fresh: 'no' | 'day' | 'random'; readonly atMost?: number | undefined }
const mostSpillRounds = 50, words = (text: string): UserText => UserText.parse(text)

export class Calculator {
  readonly #book: Workbook
  readonly #evaluation: Evaluation
  readonly #differences: Difference[] = []
  readonly #differing = new Set<CellNode>()
  readonly #doubted: boolean
  readonly #readsLines: LineReading
  #workings: Workings
  #behind: readonly PlacedCell[] = []
  #unsure: readonly PlacedCell[] = []
  #starts: readonly StartingValue[] = []
  readonly #uncertainBefore = new Map<CellNode, Scalar>()
  #restart = false
  #backTo: UserText | undefined
  readonly #reopened = new Set<CellNode>()
  constructor(book: Workbook, readsLines: LineReading = 'from an index') {
    this.#book = book
    this.#readsLines = readsLines
    this.#evaluation = new Evaluation(book.calculation)
    this.#workings = new Workings(book, this.#evaluation, readsLines)
    this.#doubted = this.#open()
  }
  close(): void { this.#workings.cells.close() }
  get workings(): Workings { this.#catchUp(); return this.#workings }
  get doubted(): boolean { return this.#doubted }
  get unfinished(): boolean { return this.#evaluation.unfinished }
  get settled(): boolean { return this.#book.settled }
  readonly differences = (): readonly Difference[] => this.#differences
  readonly loops = (): readonly PlacedCell[] => [...this.#evaluation.loops].map(placeOf)
  readonly onlyExcel = (): readonly PlacedCell[] => [...this.#evaluation.onlyExcelCells].map(placeOf)
  readonly fallBehind = (touched: Touched, cells: readonly PlacedCell[], unsure: readonly PlacedCell[], spilled: boolean): void => {
    for (const one of touched.offered) if (one.value === undefined || one.reads !== undefined) this.#evaluation.offer(one)
    this.#unsure = [...this.#unsure, ...unsure]
    this.#behind = [...this.#behind, ...touched.cells, ...cells]
    if (touched.everything || touched.moved.has('names') || spilled) this.#restart = true
  }
  readonly readAhead = (): void => { if (!this.settled) this.fallBehind(this.#book.touched, [], [], false) }
  readonly startFrom = (values: readonly StartingValue[], moment: MovedMoment | undefined, uncertain: readonly StartingValue[]): void => {
    for (const { sheet, row, column, value } of uncertain) {
      const node = this.#workings.cells.keyed(sheet, row, column, false)
      if (node !== undefined) this.#uncertainBefore.set(node, value)
    }
    this.#starts = [...this.#starts, ...values]
    if (moment !== undefined && moment.to !== null && moment.from === (this.#backTo ?? this.#book.calculation.moment ?? null)) this.#backTo = moment.to
  }

  readonly recalculate = (request: Request): readonly MovedResult[] => {
    const { day, moment: known } = this.#book.calculation, moment = request.fresh === 'no' ? this.#backTo ?? known ?? words(request.now) : words(request.now)
    this.#backTo = undefined
    const moved = this.#recalculated(request, momentIn(day ?? moment, this.#book.calculation.date1904))
    this.#uncertainBefore.clear()
    this.#book.putMoment(day === undefined && (this.#workings.desk.asking('day').size > 0 || this.#workings.standing.askedInTrials('day')) ? moment : undefined)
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
    const kinds = kindsBesideCells.filter((kind) => kind !== 'names' && (touched.moved.has(kind) || kind === 'day' && dayMoved)), asking = kinds.flatMap(this.#workings.asking)
    const seeds = this.#replaced(touched.cells)
    for (const { sheet, row, column } of touched.offered) { const node = this.#workings.cells.keyed(sheet, row, column, false); if (node !== undefined) seeds.add(node) }
    for (const node of this.#changedMeanwhile(touched.cells)) for (const near of [node, ...this.#workings.spills.needing(node)]) seeds.add(near)
    const quiet = this.#quietly()
    for (const node of this.#differing) if (node.kind === 'spilling') seeds.add(node)
    if (touched.moved.has('names')) for (const node of this.#workings.readNamesAgain()) seeds.add(node)
    for (const node of asking) if (node.calculates) seeds.add(node)
    for (const node of quiet) if (kinds.includes('day') && this.#book.calculation.moment !== undefined || this.#workings.standing.declared(node).some((kind) => kinds.includes(kind))) seeds.add(node)
    if (seeds.size > 0) for (const node of this.#workings.standing.unsureNow()) seeds.add(node)
    const starts = this.#startingValues()
    for (const [node, value] of starts) if (this.#evaluation.loops.has(node) && isFailure(node.value) && !isFailure(value)) seeds.add(node)
    if (seeds.size === 0 && quiet.size === 0 && this.#differing.size === 0) return []
    return this.#incrementally(seeds, quiet, starts, touched.moved.has('names') && touched.cells.length === 0)
  }
  blockedSize({ sheet, row, column }: PlacedCell): { readonly rows: number; readonly columns: number } | undefined {
    const node = this.workings.cells.keyed(sheet, row, column, false)
    const blocked = node === undefined ? undefined : this.#evaluation.crampedOf(node)
    return blocked === undefined ? undefined : { rows: blocked.rows, columns: blocked.columns }
  }
  readonly savedAnswer = ({ sheet, row, column }: PlacedCell): Pick<OfferedResult, 'value' | 'reads'> | undefined => { const node = this.#workings.cells.keyed(sheet, row, column, false); return node === undefined ? undefined : this.#evaluation.savedAnswer(node) }
  #startingValues(): ReadonlyMap<CellNode, Scalar> {
    const starts = this.#book.calculation.loops ? this.#starts : []
    this.#starts = []
    return new Map(starts.flatMap(({ sheet, row, column, value }) => { const node = this.#workings.cells.keyed(sheet, row, column, false); return node?.calculates === true ? [[node, value]] : [] }))
  }
  #catchUp(): void {
    this.#workings.desk.moment = this.#stated() ?? this.#workings.desk.moment
    if (this.#restart) this.#rebuild(true)
    else if (this.#behind.length > 0) this.#incrementally(new Set(), this.#quietly())
  }
  #stated(): Moment | undefined {
    const { day, moment, date1904 } = this.#book.calculation, said = day ?? moment
    return said === undefined ? undefined : momentIn(said, date1904)
  }
  #quietly(): Set<CellNode> {
    const behind = this.#behind
    this.#behind = []
    return this.#replaced(behind)
  }
  #changedMeanwhile(now: readonly PlacedCell[]): readonly CellNode[] {
    if (this.#behind.length === 0) return []
    const nodeAt = ({ sheet, row, column }: PlacedCell): CellNode | undefined => this.#workings.cells.keyed(sheet, row, column, false), touched = new Set(now.map(nodeAt))
    return this.#behind.flatMap((cell) => { const node = nodeAt(cell); return node !== undefined && touched.has(node) ? [node] : [] })
  }
  #replaced(cells: readonly PlacedCell[]): Set<CellNode> {
    const { cells: all, spills } = this.#workings, seeds = new Set<CellNode>()
    for (const { sheet, row, column } of cells) {
      const node = all.keyed(sheet, row, column, true)
      if (node === undefined) continue
      const { changed, freed } = this.#workings.replace(node)
      for (const follower of freed) for (const near of [follower, ...spills.needing(follower)]) seeds.add(near)
      if (!changed) continue
      seeds.add(node)
      for (const owner of spills.needing(node)) seeds.add(owner)
    }
    return seeds
  }
  #open(): boolean {
    this.#evaluation.workAtMost()
    const { calculation, originalDoubt } = this.#book, { desk } = this.#workings, all = this.#workings.calculating
    desk.moment = this.#stated()
    this.#evaluate('opening', all, true)
    const { before } = this.#evaluation, ours = this.#ownPlace(all)
    for (const [node, was] of before) if (!ours.has(node) && this.#differs(node, was)) {
      this.#differing.add(node)
      if (was.state !== 'none' && was.state !== 'missing' && !this.#evaluation.loops.has(node)) this.#differences.push({ ...placeOf(node), saved: was.value, calculated: node.value })
    }
    for (const node of all) if (node.kind === 'spilling' && !this.#workings.spills.fits(node) && node.usable && !this.#evaluation.onlyExcelCells.has(node)) this.#differing.add(node)
    const doubted = originalDoubt !== undefined || calculation.mode === 'manual' || this.#differences.length > 0
    if (doubted) this.#doubt()
    for (const node of all) this.#settleQuietly(node)
    this.#evaluation.remember(all)
    this.#evaluation.rememberDraws(desk.asking('draws'))
    return doubted
  }
  #ownPlace(all: readonly CellNode[]): ReadonlySet<CellNode> {
    const { ripple, cells } = this.#workings, telling = tellingThePlace(this.#book, cells, all), reached = new Set<CellNode>(), again = new Set<CellNode>(), missing = (node: CellNode): void => { if (node.state !== 'calculated') { node.state = 'missing'; node.value = null } }
    if (telling.length === 0) return reached
    ripple.from(telling, (node) => { if (node.calculates) reached.add(node) })
    ripple.from([...reached].filter((n) => n.state !== 'calculated'), (node) => { if (node.calculates) again.add(node) })
    for (const node of again) missing(node)
    if (again.size > 0) this.#evaluate('opening', [...again], true)
    for (const node of reached) { missing(node); this.#write(node, true) }
    return reached
  }
  #differs(node: CellNode, was: Before): boolean {
    return node.state === 'calculated' && (was.state !== 'saved' && was.state !== 'calculated' || !agree(was.value, node.value))
  }
  #doubt(): void {
    const again: CellNode[] = [], unknown = [...this.#evaluation.onlyExcelCells].filter((n) => n.state === 'saved')
    if (unknown.length === 0) return
    this.#workings.ripple.from(unknown, (node) => {
      if (!node.calculates) return
      load(node, this.#workings.cells.cellOf(node))
      again.push(node)
    })
    for (const node of again) node.kind = kindBefore(node)
    for (const node of unknown) node.state = 'may_be_old'
    this.#evaluate('opening', again, true)
    for (const node of again) if (!node.usable) this.#differing.delete(node)
  }
  #settleQuietly(node: CellNode): void {
    const { cells } = this.#workings, cell = cells.cellOf(node), before = cell?.result
    if (cell === undefined || this.#differing.has(node)) return
    const { sheetId, rowKey, columnKey } = node.at
    if (node.state === 'calculated' && before?.state === 'saved') this.#book.putResult(sheetId, rowKey, columnKey, { state: 'calculated', value: before.value })
    else if (node.state !== 'calculated' && node.state !== before?.state) this.#book.putResult(sheetId, rowKey, columnKey, resultOf(node))
  }

  #rebuild(onlyMoved: boolean, draws = false): readonly MovedResult[] {
    const reliant = new Set(this.#workings.cells.all.filter((n) => n.relies).map((n) => n.name))
    this.#behind = []
    this.#unsure = []
    this.#restart = false
    this.#differing.clear()
    const { cells: before, desk } = this.#workings
    before.close()
    this.#workings = new Workings(this.#book, this.#evaluation, this.#readsLines, desk)
    const { calculating, orphans } = this.#workings
    for (const node of calculating) if (reliant.has(node.name)) node.relies = true
    this.#evaluation.starts = this.#startingValues()
    this.#evaluate('rebuilding', calculating, onlyMoved, { draws })
    this.#evaluation.starts = new Map()
    this.#workTables('rebuilding', calculating, draws)
    return this.#written(orphans, (was, node) => was.state === node.state && agree(was.value, node.value))
  }
  #incrementally(seeds: ReadonlySet<CellNode>, quiet: ReadonlySet<CellNode>, starts: ReadonlyMap<CellNode, Scalar> = new Map(), quietLoops = false): readonly MovedResult[] {
    const { ripple } = this.#workings, real = new Set<CellNode>(), silent = new Set<CellNode>(), differing = new Set(this.#differing)
    const { loops } = this.#evaluation, unsure = new Set(this.#unsure.flatMap((c) => this.#workings.cells.keyed(c.sheet, c.row, c.column, false) ?? [])), certain = (node: CellNode): boolean => silent.has(node) && (!unsure.has(node) || loops.has(node))
    this.#differing.clear()
    this.#unsure = []
    ripple.from(seeds, (node) => { real.add(node) })
    ripple.from(quiet, (node) => { if (!real.has(node)) silent.add(node) })
    const nodes = [...real, ...silent].filter((n) => n.calculates)
    this.#workings.reads.begin(new Set([...real].filter((n) => !n.calculates)))
    this.#keepTables(nodes, silent)
    this.#evaluation.starts = starts
    this.#evaluate('editing', nodes, quietLoops)
    this.#evaluation.starts = new Map()
    if (silent.size > 0 && seeds.size > 0) ripple.from([...seeds, ...[...silent].filter((n) => n.kind === 'shown' && n.owner !== undefined && real.has(n.owner))], (node) => { if (silent.delete(node) && node.kind === 'data table') this.#reopened.add(node.owner ?? node); real.add(node) })
    this.#workTables('editing', [...real], false)
    for (const [node, was] of this.#evaluation.before) if (certain(node) && (!agree(was.value, node.value) || was.state === 'calculated' && node.state !== 'calculated')) { node.value = was.value; node.state = was.state }
    for (const [node, value] of this.#uncertainBefore) {
      if (real.has(node) && node.state === 'out_of_date' && sameScalar(node.value, value)) {
        node.state = 'may_be_old'
        this.#evaluation.remember([node])
      }
    }
    this.#evaluation.remember([...silent].filter((n) => n.calculates))
    return this.#written([...seeds, ...differing], (was, node) => certain(node) || !differing.has(node) && was.state === node.state && (quiet.has(node) ? agree : sameScalar)(was.value, node.value))
  }
  #evaluate(mood: Mood, nodes: readonly CellNode[], quietLoops: boolean, { draws = false, wanted = nodes, was, trying = false }: { readonly trying?: boolean; readonly draws?: boolean; readonly wanted?: readonly CellNode[]; readonly was?: ReadonlyMap<CellNode, Before> } = {}): void {
    const { spills, ripple } = this.#workings
    this.#evaluation.begin(mood, this.#book.calculation, quietLoops, draws)
    if (was !== undefined) this.#evaluation.recall(was)
    if (mood !== 'editing') this.#workings.reads.begin(new Set())
    for (const node of nodes) node.step = steps.waiting
    this.#evaluation.run(wanted)
    let owners = [...this.#evaluation.before.keys()].filter((n) => n.kind === 'spilling')
    if (mood === 'opening') { for (const owner of owners) spills.noteCramped(owner); return }
    for (let round = 0; owners.length > 0; round++) {
      const seeds = owners.flatMap((owner) => spills.settle(owner)), next: CellNode[] = []
      if (seeds.length === 0) return
      ripple.from(seeds, (node) => { if (node.calculates) { node.step = steps.waiting; next.push(node) } })
      if (!trying) for (const node of next) if (node.kind === 'data table' && this.#evaluation.given.has(node)) this.#reopened.add(node.owner ?? node)
      this.#evaluation.run(next)
      owners = next.filter((n) => n.kind === 'spilling')
      if (round >= mostSpillRounds) { for (const owner of owners) this.#giveUp(owner); return }
    }
  }
  #trials(): Trials {
    return new Trials(this.#workings, this.#evaluation, (nodes, wanted, given) => {
      const { given: before } = this.#evaluation
      this.#evaluation.given = given ? before : new Map()
      this.#evaluate('editing', nodes, false, { wanted, trying: true })
      this.#evaluation.given = before
      return this.#evaluation.before
    })
  }
  readonly seek = <T>(input: PlacedCell, result: PlacedCell, work: (attempt: (value: Scalar) => Result | undefined) => T): T | 'apart' => {
    const { cells } = this.workings, from = cells.keyed(input.sheet, input.row, input.column, true), to = cells.keyed(result.sheet, result.row, result.column, true), trials = this.#trials()
    return from === undefined || to === undefined || !trials.reaches(from, to) ? 'apart' : trials.run([from], reachedFrom(this.#workings.ripple, [from]), [to], (attempt) => work((value) => { attempt([value]); return resultOf(to) }))
  }
  readonly suppose = <T>(inputs: readonly (PlacedCell & { readonly value: Scalar })[], work: () => T): T | undefined => {
    const from: CellNode[] = []
    for (const input of inputs) {
      const node = this.workings.cells.keyed(input.sheet, input.row, input.column, true)
      if (node === undefined) return undefined
      from.push(node)
    }
    const reached = reachedFrom(this.#workings.ripple, from)
    return this.#trials().run(from, reached, reached, (attempt) => { attempt(inputs.map((input) => input.value)); return work() })
  }
  #keepTables(nodes: readonly CellNode[], silent: ReadonlySet<CellNode>): void {
    const given = new Map(this.#evaluation.given)
    for (const node of nodes) if (node.kind === 'data table') { if (silent.has(node) && node.state === 'calculated') given.set(node, node.value); else given.delete(node) }
    this.#evaluation.given = given
  }
  #workTables(mood: Mood, nodes: readonly CellNode[], unlimited: boolean): void {
    const owners = new Set(nodes.flatMap((n) => (n.kind === 'data table' && !n.usable ? [n.owner ?? n] : []))), { ripple, standing } = this.#workings
    const takeReopened = (): void => { for (const owner of this.#reopened) owners.add(owner); this.#reopened.clear() }
    takeReopened()
    let left = standing.tableCount * 3
    for (const owner of owners) {
      owners.delete(owner)
      const was = new Map(this.#evaluation.before), block = left-- > 0 ? this.#trials().table(owner, unlimited) : undefined, given = new Map(this.#evaluation.given), own = [owner, ...[...owner.users].filter((n) => n.owner === owner)], next: CellNode[] = []
      let moved = false
      for (const node of own) {
        const before = given.get(node), now = block === undefined ? undefined : block.at(node.at.row - owner.at.row, node.at.column - owner.at.column) ?? 0
        if (now === undefined ? before === undefined : before !== undefined && sameScalar(before, now)) continue
        moved = true
        if (now === undefined) given.delete(node); else given.set(node, now)
      }
      if (moved) ripple.from(own, (node) => { if (node.calculates) next.push(node); if (node.kind === 'data table' && (node.owner ?? node) !== owner) owners.add(node.owner ?? node) })
      this.#evaluation.given = given
      this.#evaluate(mood, next, false, { was })
      takeReopened()
    }
  }
  #giveUp(owner: CellNode): void {
    for (const follower of this.#workings.spills.drop(owner)) this.#evaluation.drop(follower)
    this.#evaluation.drop(owner)
    owner.state = 'calculated'
    owner.value = failures.spill
  }
  #written(others: readonly CellNode[], same: (was: Before, node: CellNode) => boolean): readonly MovedResult[] {
    this.#evaluation.rememberDraws(this.#workings.desk.asking('draws'))
    this.#workings.cells.calculated()
    const moved: MovedResult[] = [], { before } = this.#evaluation
    const write = (node: CellNode, changed: boolean): void => { const done = this.#write(node, changed); if (done !== undefined) moved.push(done) }
    for (const [node, was] of before) { const changed = !same(was, node); if (changed || node.kind === 'spilling' || node.kind === 'shown' || node.kind === 'typed') write(node, changed) }
    for (const node of new Set(others)) if (!before.has(node)) write(node, true)
    return moved
  }
  #write(node: CellNode, changed: boolean): MovedResult | undefined {
    const { cells } = this.#workings, cell = cells.cellOf(node), sheet = cells.sheet(node.at.sheet), { sheetId, rowKey, columnKey } = node.at, before = cell?.result
    if (node.kind === 'typed') {
      if (cell?.spilledFrom === undefined) return undefined
      this.#book.putSpill(sheetId, rowKey, columnKey, undefined, undefined)
      return { ...placeOf(node), before, after: undefined, spill: { before: { from: cell.spilledFrom, area: undefined }, after: { from: undefined, area: undefined } } }
    }
    const next = resultOf(node), after = !changed || before !== undefined && next !== undefined && sameResult(before, next) ? before : next
    if (node.kind === 'shown' && node.owner !== undefined) {
      const from = { row: node.owner.at.rowKey, column: node.owner.at.columnKey }, had = cell?.spilledFrom
      if (after === before && had?.row === from.row && had.column === from.column) return undefined
      this.#book.putSpill(sheetId, rowKey, columnKey, from, after)
      return { ...placeOf(node), before, after, spill: had === undefined ? { before: { from: undefined, area: undefined }, after: { from, area: undefined } } : undefined }
    }
    const block = this.#evaluation.blockOf(node), area = block === undefined || sheet === undefined ? undefined : areaOfBox(sheet, roomFor(node, block)), had = cell?.formula?.area
    const grown = node.kind === 'spilling' && !sameArea(had, area) && !(area === undefined && had !== undefined && had.fromRow === had.toRow && had.fromColumn === had.toColumn)
    if (after === before && !grown) return undefined
    if (after !== before) this.#book.putResult(sheetId, rowKey, columnKey, after)
    if (grown) this.#book.putSpillArea(sheetId, rowKey, columnKey, area)
    return { ...placeOf(node), before, after, spill: grown ? { before: { from: undefined, area: had }, after: { from: undefined, area } } : undefined }
  }
}
const kindBefore = (node: CellNode): CellNode['kind'] => node.owner?.kind === 'data table' ? 'data table' : node.kind
const sameArea = (a: Area | undefined, b: Area | undefined): boolean => a === b || a !== undefined && b !== undefined && a.fromRow === b.fromRow && a.toRow === b.toRow && a.fromColumn === b.fromColumn && a.toColumn === b.toColumn
const valueOf = (result: Result): Scalar => 'value' in result ? result.value : 'lastKnown' in result ? result.lastKnown : null
const sameResult = (a: Result, b: Result): boolean => a.state === b.state && sameScalar(valueOf(a), valueOf(b))
const placeOf = ({ at }: CellNode): PlacedCell => ({ sheet: at.sheetId, row: at.rowKey, column: at.columnKey })

export function calculatorOf(book: WorkbookReader): Calculator | undefined {
  return book.calculator instanceof Calculator ? book.calculator : undefined
}
export function startCalculating(book: Workbook): Calculator {
  const here = calculatorOf(book)
  if (here !== undefined) return here
  const made = new Calculator(book)
  book.takeTouched()
  book.calculateWith(made)
  return made
}
