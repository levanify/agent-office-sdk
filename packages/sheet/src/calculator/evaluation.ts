import { Circles } from './circles.ts'
import { SavedAnswers, old, put, type Before } from './saved-answers.ts'
import type { Scalar } from '../model/cell.ts'
import type { Calculation } from '../model/workbook.ts'
import { Block, Range, failures, type Value } from '../values/value.ts'
import { sameScalar } from './agreeing.ts'
import { steps, type CellNode } from './cell-node.ts'
import type { Desktop } from './desktop.ts'
import { NewCells } from './new-cells.ts'
import type { Reads } from './reads.ts'

export type { Before } from './saved-answers.ts'
export type Mood = 'opening' | 'rebuilding' | 'editing'
class Signal extends Error {
  readonly kind = 'signal'
}
const deepest = 1_600,
  eachCell = 4,
  eachBracket = 2,
  usualWork = 10_000_000,
  smallWork = 1_000

export class Evaluation {
  readonly onlyExcel = new Signal('Only Excel can work this out')
  readonly #unanswered = new Signal('This uses a cell that has no current answer')
  readonly #tooMuch = new Signal('This takes more work than there is time for')
  readonly noDay = new Signal('Nobody has said what day it is')
  readonly noDraw = new Signal('This random number stays as it is')
  readonly #tooDeep = new Signal('This has to be taken apart first')
  readonly #blocks = new Map<CellNode, Block>()
  readonly #cramped = new Map<CellNode, Block>()
  readonly #cache = new SavedAnswers(
    (node) => this.#reads?.fingerprint(node),
    (node) => {
      this.#current = node
      const reads = this.#reads?.fingerprint(node) ?? ''
      this.#current = undefined
      return reads
    },
    () => this.#settings.random,
  )
  readonly forgetAnswer = this.#cache.forgetAnswer
  readonly offer = this.#cache.offer
  readonly savedAnswer = this.#cache.savedAnswer
  readonly #onlyExcelCells = new Set<CellNode>()
  readonly #cut = new Set<CellNode>()
  readonly #listless = new Set<CellNode>()
  readonly #newCells = new NewCells()
  #given: ReadonlyMap<CellNode, Scalar> = new Map()
  #starts: ReadonlyMap<CellNode, Scalar> = new Map()
  #desk: Desktop | undefined
  #settings: Calculation
  #path: CellNode[] = []
  #was = new Map<CellNode, Before>()
  readonly #circles = new Circles({
    present: () => ({
      before: this.#was,
      settings: this.#settings,
      quiet: this.#quietLoops,
      opening: this.#mood === 'opening',
    }),
    cache: this.#cache,
    listOf: (node) => this.#blocks.get(node),
    again: (node) => {
      this.#again(node)
    },
  })
  #current: CellNode | undefined
  #counter = 0
  #left = 0
  #together = usualWork
  #depth = 0
  #mood: Mood = 'opening'
  #quietLoops = true
  #draws = false
  #round = 0
  #reads: Reads | undefined
  constructor(settings: Calculation) {
    this.#settings = settings
  }
  get current(): CellNode | undefined {
    return this.#current
  }
  get loops(): ReadonlySet<CellNode> {
    return this.#circles.loops
  }
  get onlyExcelCells(): ReadonlySet<CellNode> {
    return this.#onlyExcelCells
  }
  readonly blockOf = (node: CellNode): Block | undefined => this.#blocks.get(node)
  readonly crampedOf = (node: CellNode): Block | undefined => this.#cramped.get(node)
  readonly lacksList = (node: CellNode): boolean => this.#listless.has(node)
  readonly drop = (node: CellNode): void => {
    this.#blocks.delete(node)
    this.#listless.delete(node)
    this.#cramped.delete(node)
    this.#onlyExcelCells.delete(node)
    this.#circles.loops.delete(node)
    node.iteration = undefined
    node.unwatch()
  }
  get round(): number {
    return this.#round
  }
  readonly sitAt = (desk: Desktop, reads: Reads): void => {
    this.#desk = desk
    this.#reads = reads
  }
  readonly begin = (mood: Mood, settings: Calculation, quietLoops: boolean, draws = false): void => {
    this.#mood = mood
    this.#draws = draws
    this.#settings = settings
    this.#quietLoops = quietLoops
    this.#was = new Map()
    this.#round++
  }
  get given(): ReadonlyMap<CellNode, Scalar> {
    return this.#given
  }
  set given(next: ReadonlyMap<CellNode, Scalar>) {
    this.#given = next
  }
  set starts(next: ReadonlyMap<CellNode, Scalar>) {
    this.#starts = next
  }
  readonly recall = (was: ReadonlyMap<CellNode, Before>): void => {
    this.#was = new Map(was)
  }
  get unfinished(): boolean {
    return this.#cut.size > 0
  }
  readonly workAtMost = (work = usualWork): void => {
    this.#together = work
    this.#newCells.clear()
    this.#cut.clear()
  }
  readonly spend = (work: number): void => {
    this.#left -= work
    if (this.#left < 0) throw this.#tooMuch
  }
  readonly finish = (node: CellNode): void => {
    if (node.step === steps.waiting) this.#compute(node)
  }
  readonly attempt = (look: () => Value): Value | undefined => {
    const before = this.#left
    this.#left = Math.max(smallWork, this.#together)
    try {
      return look()
    } catch (problem) {
      if (
        problem === this.onlyExcel ||
        problem === this.#tooMuch ||
        problem === this.#unanswered ||
        problem === this.noDay ||
        problem === this.noDraw
      )
        return undefined
      throw problem
    } finally {
      this.#left = before
    }
  }
  readonly forget = (): void => {
    this.#blocks.clear()
    this.#listless.clear()
    this.#cramped.clear()
    this.#onlyExcelCells.clear()
    this.#given = new Map()
    this.#path = []
    this.#circles.clear()
  }
  get before(): ReadonlyMap<CellNode, Before> {
    return this.#was
  }

  readonly run = (nodes: readonly CellNode[]): void => {
    for (const node of nodes) {
      if (node.step !== steps.waiting) continue
      this.#enter(node)
      this.#drain(0)
    }
    this.#current = undefined
  }
  readonly read = (node: CellNode): Scalar => {
    if (node.kind === 'typed') return node.value
    if (node.step === steps.waiting) this.#compute(node)
    const user = this.#current
    if (user !== undefined) {
      if (node.step !== steps.done) {
        if (node.low < user.low) user.low = node.low
        if (node === user) user.looped = true
      }
      if (node.relies) user.relies = true
    }
    if (!node.usable && node.step !== steps.working) throw this.#unanswered
    return node.value
  }
  #enter(node: CellNode): void {
    node.step = steps.working
    node.order = node.low = ++this.#counter
    node.looped = false
    this.#path.push(node)
    if (this.#was.has(node)) return
    this.#was.set(node, { state: node.state, value: node.value, relies: node.relies, iteration: node.iteration })
    const start = this.#starts.get(node)
    if (start !== undefined) node.value = start
  }
  #compute(node: CellNode): void {
    this.#enter(node)
    if (this.#depth >= deepest) throw this.#tooDeep
    const user = this.#current,
      weight = weightOf(node)
    this.#depth += weight
    this.#work(node)
    this.#depth -= weight
    this.#current = user
    this.#path.pop()
    this.#circles.finish(node)
    this.#current = user
  }
  #showAgain(node: CellNode): boolean {
    const { owner } = node
    if (
      node.kind !== 'shown' ||
      owner === undefined ||
      owner.step !== steps.done ||
      !owner.usable ||
      this.#desk?.roundsAsShown !== false ||
      this.#before(node).state !== 'calculated'
    )
      return false
    const block = this.#blocks.get(owner),
      down = node.row - owner.row,
      right = node.column - owner.column
    if (owner.kind !== 'spilling' || block === undefined || down >= block.rows || right >= block.columns) return false
    this.#circles.loops.delete(node)
    this.#onlyExcelCells.delete(node)
    this.#listless.delete(node)
    node.iteration = undefined
    node.relies = owner.relies
    put(node, 'calculated', block.at(down, right) ?? 0)
    return true
  }
  #work(node: CellNode): void {
    this.#current = node
    if (this.#showAgain(node)) return
    node.relies = false
    this.#circles.loops.delete(node)
    node.iteration = undefined
    if (node.kind === 'spilling') this.#cramped.delete(node)
    if (node.watching !== undefined) node.unwatch()
    this.#desk?.startCell()
    this.#listless.delete(node)
    const before = this.#left,
      may = Math.max(smallWork, this.#together)
    this.#left = may
    try {
      const result = this.#result(node),
        value = result === 0 ? 0 : typeof result === 'number' && !Number.isFinite(result) ? failures.number : result
      if (this.#desk?.keepsFromFile(node, this.#before(node), value) === true) throw this.onlyExcel
      put(node, 'calculated', value)
      this.#onlyExcelCells.delete(node)
    } catch (problem) {
      if (problem === this.onlyExcel) this.#askExcel(node)
      else if (problem === this.#tooMuch) this.#leaveOff(node)
      else if (problem === this.#unanswered) this.#cannotTell(node)
      else if (problem === this.noDay || problem === this.noDraw) this.#keepForNow(node)
      else throw problem
    } finally {
      this.#together -= may - Math.max(0, this.#left)
      this.#left = before
    }
  }
  #result(node: CellNode): Scalar {
    const desk = this.#desk,
      { program, owner } = node
    if (desk === undefined) throw new Error('Nobody sits at the desk')
    if (node.kind === 'shown') {
      if (owner === undefined) return null
      const first = this.read(owner),
        block = this.#blocks.get(owner),
        down = node.at.row - owner.at.row,
        right = node.at.column - owner.at.column,
        shown = (value: Scalar): Scalar => desk.precise(node, value ?? 0)
      if (block === undefined && this.#listless.has(owner)) throw this.#tooMuch
      if (block === undefined) {
        if (owner.step === steps.working) return this.#before(node).value
        return owner.kind === 'block' ? first : null
      }
      if (owner.kind === 'spilling')
        return down < block.rows && right < block.columns ? shown(block.at(down, right)) : null
      const r = block.rows === 1 ? 0 : down,
        c = block.columns === 1 ? 0 : right
      return r < block.rows && c < block.columns ? shown(block.at(r, c)) : failures.missing
    }
    const given = node.kind === 'data table' ? this.#given.get(node) : undefined
    if (given !== undefined) {
      node.relies = true
      return desk.precise(node, given)
    }
    if (program?.pattern === undefined) throw this.onlyExcel
    const value = program.pattern.run({ references: desk.programs.referencesFor(node, this.read), words: undefined })
    if (node.kind === 'plain') return desk.precise(node, desk.one(value) ?? 0)
    return this.#keepBlock(node, value, desk)
  }
  #keepBlock(node: CellNode, value: Value, desk: Desktop): Scalar {
    if (!(value instanceof Block || (value instanceof Range && !value.single))) {
      this.#blocks.delete(node)
      return desk.precise(node, desk.one(value) ?? 0)
    }
    const block = desk.block(value)
    if (node.kind === 'spilling' && !desk.hasRoom(node, block)) {
      this.#blocks.delete(node)
      this.#cramped.set(node, block)
      return failures.spill
    }
    if (node.kind === 'spilling' && !this.#newCells.fits(node, block, this.spend)) throw this.#tooMuch
    this.#blocks.set(node, block)
    return desk.precise(node, block.at(0, 0) ?? 0)
  }
  #before(node: CellNode): Before {
    return this.#was.get(node) ?? { state: node.state, value: node.value, relies: node.relies }
  }
  #askExcel(node: CellNode): void {
    const was = this.#before(node)
    this.#blocks.delete(node)
    this.#onlyExcelCells.add(node)
    this.#cache.takeOffered(node)
    if (this.#mood === 'opening') {
      if (was.state === 'none') put(node, 'missing', null)
      else if (this.#desk?.onlyDoubted(node, was) === true) put(node, 'saved', was.value)
      else put(node, was.state === 'calculated' && node.kind !== 'data table' ? 'saved' : was.state, was.value)
    } else put(node, ...(this.#cache.answered(node) ?? old(was)))
    node.relies = true
  }
  #leaveOff(node: CellNode): void {
    const was = this.#before(node)
    this.#cut.add(node)
    this.#listless.add(node)
    if (this.#mood !== 'opening') {
      this.#cannotTell(node)
      return
    }
    put(node, was.state === 'none' ? 'missing' : was.state, was.value)
    node.relies = was.relies
  }
  #cannotTell(node: CellNode): void {
    const was = this.#before(node)
    this.#blocks.delete(node)
    this.#listless.add(node)
    node.relies = true
    if (was.state === 'none') put(node, 'missing', null)
    else if (this.#mood === 'opening')
      put(node, was.state === 'saved' || was.state === 'calculated' ? 'may_be_old' : was.state, was.value)
    else if (
      was.state === 'may_be_old' &&
      (this.#mood === 'rebuilding' ? this.#cache.answered(node) !== undefined : this.#reads?.inputsMoved(node) !== true)
    )
      put(node, 'may_be_old', was.value)
    else put(node, ...old(was))
  }
  #keepForNow(node: CellNode): void {
    const { state, value } = this.#before(node),
      drew = this.#mood === 'rebuilding' ? this.#cache.drew(node) : undefined
    if (drew !== undefined) put(node, drew.state, drew.value)
    else put(node, ...(state === 'none' ? (['missing', null] as const) : ([state, value] as const)))
  }
  readonly keepsDraw = (node: CellNode): boolean => {
    const { state } = this.#before(node),
      usable = state === 'saved' || state === 'calculated'
    return (
      usable &&
      (this.#mood === 'opening' ||
        (this.#mood === 'rebuilding' && !this.#draws && this.#cache.drew(node) !== undefined))
    )
  }
  readonly movedHere = (node: CellNode): boolean => {
    const was = this.#was.get(node)
    return (
      was !== undefined && node.step === steps.done && (was.state !== node.state || !sameScalar(was.value, node.value))
    )
  }
  #again(node: CellNode): void {
    const floor = this.#path.length,
      depth = this.#depth
    for (;;) {
      this.#depth = 1
      try {
        this.#work(node)
        this.#depth = depth
        return
      } catch (problem) {
        if (problem !== this.#tooDeep) throw problem
        this.#drain(floor)
      }
    }
  }
  #drain(floor: number): void {
    for (let top = this.#path.at(-1); top !== undefined && this.#path.length > floor; top = this.#path.at(-1)) {
      this.#depth = 1
      try {
        this.#work(top)
      } catch (problem) {
        if (problem === this.#tooDeep) continue
        throw problem
      }
      this.#path.pop()
      this.#circles.finish(top)
    }
  }
  readonly remember = (nodes: Iterable<CellNode>): void => {
    for (const node of nodes)
      if ((this.#onlyExcelCells.has(node) || node.relies) && (node.state === 'saved' || node.state === 'may_be_old'))
        this.#cache.keepAnswer(node)
  }
  readonly rememberDraws = (nodes: Iterable<CellNode>): void => {
    for (const node of nodes)
      if (node.usable && node.step === steps.done && !this.#blocks.has(node) && !this.#cramped.has(node))
        this.#cache.rememberDraw(node)
  }
}
const weightOf = ({ program }: CellNode): number => eachCell + eachBracket * (program?.pattern?.depth ?? 0)
