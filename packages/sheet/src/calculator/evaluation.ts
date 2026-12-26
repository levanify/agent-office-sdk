import { neverOver, type IsOver, type Steps } from '@office/core'
import { Circles } from './circles.ts'
import { SavedAnswers, old, put, type Before } from './saved-answers.ts'
import type { Scalar } from '../model/cell.ts'
import type { Calculation } from '../model/workbook.ts'
import { Block, Range, failures, type Value } from '../values/value.ts'
import { sameScalar } from './agreeing.ts'
import { steps, weightOf, type CellNode } from './cell-node.ts'
import { listShownBy, shownIn } from './shown-cells.ts'
import { Signals } from './signals.ts'
import type { Desktop } from './desktop.ts'
import { NewCells } from './new-cells.ts'
import type { Reads } from './reads.ts'
import type { Ripple } from './ripple.ts'
import type { Answer } from './rust-cells.ts'
import { Sparing } from './sparing.ts'
import { Turn } from './turn.ts'
import { openedForExcel, openedUntold } from './without-an-answer.ts'
import { WorkLimit } from './work-limit.ts'

export type { Before } from './saved-answers.ts'
export type Mood = 'opening' | 'rebuilding' | 'editing'
const deepest = 1_600
export interface Partner {
  readonly look: (node: CellNode) => void
  readonly tell: (value: Scalar) => void
}

export class Evaluation {
  readonly signals = new Signals()
  readonly #limit = new WorkLimit(this.signals)
  readonly spend = this.#limit.spend
  readonly attempt = this.#limit.attempt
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
  readonly #sparing = new Sparing({
    listOf: (node) => this.#blocks.get(node),
    work: (node) => {
      this.run([node])
    },
  })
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
    done: this.#sparing.done,
  })
  #asleepBy: (node: CellNode) => number = () => 0
  #partner: Partner | undefined
  #solving: ReadonlySet<CellNode> = new Set()
  #current: CellNode | undefined
  #counter = 0
  #depth = 0
  readonly #turn = new Turn()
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
  readonly sitAt = (desk: Desktop, reads: Reads, ripple?: Ripple): void => {
    this.#sparing.sitAt(ripple)
    this.#desk = desk
    this.#reads = reads
  }
  readonly begin = (mood: Mood, settings: Calculation, quietLoops: boolean, draws = false, trying = false): void => {
    this.#sparing.begin(trying)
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
  readonly workAtMost = (work?: number): void => {
    this.#limit.atMost(work)
    this.#newCells.clear()
    this.#cut.clear()
  }
  readonly finish = (node: CellNode): void => {
    if (node.step === steps.waiting && this.#partner === undefined) this.#compute(node)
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
  readonly leaveLoops = (hasLeft: (node: CellNode) => boolean): void => {
    for (const node of this.#circles.loops) {
      if (!hasLeft(node)) continue
      this.#circles.loops.delete(node)
      node.iteration = undefined
    }
  }
  readonly backInLoops = (nodes: readonly CellNode[]): void => {
    for (const node of nodes) this.#circles.loops.add(node)
  }
  readonly putBack = (node: CellNode, was: Before, list: Block | undefined): void => {
    if (list === undefined) this.#blocks.delete(node)
    else this.#blocks.set(node, list)
    node.value = was.value
    node.state = was.state
    node.relies = was.relies
    node.iteration = was.iteration
    node.step = steps.done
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
  };
  *running(nodes: readonly CellNode[], isOver: IsOver): Steps<void> {
    this.#turn.endsWhen(isOver)
    for (const node of nodes) {
      if (node.step !== steps.waiting) continue
      this.#enter(node)
      while (this.#path.length > 0) {
        if (this.#turn.isOver()) yield
        this.#turn.begin(this.#path.at(-1))
        this.#top()
      }
    }
    this.#turn.endsWhen(neverOver)
    this.#current = undefined
  }
  readonly asleepWith = (asleepBy: (node: CellNode) => number): void => {
    this.#asleepBy = asleepBy
  }
  readonly partnerWith = (partner: Partner | undefined, rank = 0): void => {
    this.#partner = partner
    this.#sparing.ranksFrom(rank)
  }
  readonly recordBefore = (node: CellNode, was: Before): void => {
    if (!this.#was.has(node)) this.#was.set(node, was)
  }
  readonly answer = (node: CellNode): Answer => {
    this.recordBefore(node, { state: node.state, value: node.value, relies: node.relies, iteration: node.iteration })
    const user = this.#current
    node.step = steps.working
    node.looped = false
    try {
      if (node.owner !== undefined) this.#partner?.look(node.owner)
      this.#work(node)
    } catch (problem) {
      if (problem !== this.signals.waiting) throw problem
      node.step = steps.done
      return 'waits'
    } finally {
      this.#current = user
    }
    node.step = steps.done
    if (!node.usable || node.relies || node.looped) return 'unsettled'
    this.#partner?.tell(node.value)
    return 'settled'
  }
  readonly leftOff = (node: CellNode): boolean => !this.#blocks.has(node) && this.#listless.has(node)
  readonly solve = (members: readonly CellNode[]): boolean | 'waits' => {
    this.#solving = new Set(members)
    for (const node of members) {
      node.step = steps.waiting
      this.#blocks.delete(node)
      this.#listless.delete(node)
      this.#cramped.delete(node)
    }
    try {
      this.run(members)
    } catch (problem) {
      if (problem !== this.signals.waiting) throw problem
      this.#path = []
      this.#current = undefined
      this.#depth = 0
      this.#circles.leave()
      for (const node of members) node.step = steps.done
      return 'waits'
    } finally {
      this.#solving = new Set()
    }
    return members.every((node) => node.usable && !node.relies)
  }
  readonly runMoved = (nodes: readonly CellNode[], seeds: Iterable<CellNode>): void => {
    if (!this.#sparing.run(nodes, seeds)) this.run(nodes)
  }
  readonly read = (node: CellNode): Scalar => {
    if (node.kind === 'typed') return node.value
    if (this.#partner !== undefined && !this.#solving.has(node)) this.#partner.look(node)
    else if (node.step === steps.waiting) this.#compute(node)
    const user = this.#current
    if (user !== undefined) {
      if (node.step !== steps.done) {
        if (node.low < user.low) user.low = node.low
        if (node === user) user.looped = true
      }
      if (node.relies) user.relies = true
      this.#sparing.read(node, user)
    }
    if (!node.usable && node.step !== steps.working) throw this.signals.unanswered
    return node.value
  }
  #enter(node: CellNode): void {
    node.step = steps.working
    node.order = node.low = ++this.#counter
    node.looped = false
    this.#path.push(node)
    this.#sparing.entered(node)
    if (this.#was.has(node)) return
    this.#was.set(node, { state: node.state, value: node.value, relies: node.relies, iteration: node.iteration })
    if (this.#starts.has(node)) node.value = this.#starts.get(node) ?? null
  }
  #compute(node: CellNode): void {
    this.#enter(node)
    if (this.#depth >= deepest || this.#turn.stops(this.#counter)) throw this.signals.tooDeep
    const user = this.#current,
      weight = weightOf(node)
    this.#depth += weight
    this.#work(node)
    this.#depth -= weight
    this.#current = user
    this.#path.pop()
    this.#finished(node)
    this.#current = user
  }
  #work(node: CellNode): void {
    this.#current = node
    this.#circles.loops.delete(node)
    this.#listless.delete(node)
    node.iteration = undefined
    const { owner } = node,
      list = owner === undefined ? undefined : listShownBy(node, owner, this.#blocks.get(owner))
    node.relies = list !== undefined && owner?.relies === true
    if (list !== undefined && owner !== undefined && this.#desk?.roundsAsShown === false)
      if (this.#before(node).state === 'calculated') {
        this.#onlyExcelCells.delete(node)
        put(node, 'calculated', shownIn(list, node, owner))
        return
      }
    if (node.kind === 'spilling') this.#cramped.delete(node)
    if (node.watching !== undefined) node.unwatch()
    this.#desk?.startCell()
    const before = this.#limit.left,
      opened = this.#limit.opens()
    let isWaiting = false
    try {
      const result = this.#result(node),
        value = result === 0 ? 0 : typeof result === 'number' && !Number.isFinite(result) ? failures.number : result
      if (this.#desk?.keepsFromFile(node, this.#before(node), value) === true) throw this.signals.onlyExcel
      put(node, 'calculated', value)
      this.#onlyExcelCells.delete(node)
    } catch (problem) {
      isWaiting = problem === this.signals.waiting
      if (problem === this.signals.onlyExcel) this.#askExcel(node)
      else if (problem === this.signals.tooMuch) this.#leaveOff(node)
      else if (problem === this.signals.unanswered) this.#cannotTell(node)
      else if (problem === this.signals.noDay || problem === this.signals.noDraw) this.#keepForNow(node)
      else throw problem
    } finally {
      this.#limit.closes(before, opened, !this.#turn.hasStopped && !isWaiting)
    }
  }
  #result(node: CellNode): Scalar {
    const desk = this.#desk,
      { program, owner } = node
    if (desk === undefined) throw new Error('Nobody sits at the desk')
    if (node.kind === 'shown') {
      if (owner === undefined) return null
      const first = this.read(owner),
        block = this.#blocks.get(owner)
      if (block === undefined && this.#listless.has(owner)) throw this.signals.tooMuch
      if (block === undefined) {
        if (owner.step === steps.working) return this.#before(node).value
        return owner.kind === 'block' ? first : null
      }
      return desk.precise(node, shownIn(block, node, owner))
    }
    const given = node.kind === 'data table' ? this.#given.get(node) : undefined
    if (given !== undefined) {
      node.relies = true
      return desk.precise(node, given)
    }
    if (program?.pattern === undefined) throw this.signals.onlyExcel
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
    if (node.kind === 'spilling' && !this.#newCells.fits(node, block, this.spend, this.#asleepBy(node)))
      throw this.signals.tooMuch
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
    const isOnlyDoubted = (): boolean => this.#desk?.onlyDoubted(node, was) === true
    if (this.#mood === 'opening') put(node, ...openedForExcel(was, node.kind === 'data table', isOnlyDoubted))
    else put(node, ...(this.#cache.answered(node) ?? old(was)))
    node.relies = true
  }
  #leaveOff(node: CellNode): void {
    const was = this.#before(node)
    this.#cut.add(node)
    this.#listless.add(node)
    if (this.#mood === 'opening') {
      put(node, was.state === 'none' ? 'missing' : was.state, was.value)
      node.relies = was.relies
    } else this.#cannotTell(node)
  }
  #cannotTell(node: CellNode): void {
    const was = this.#before(node)
    this.#blocks.delete(node)
    this.#listless.add(node)
    node.relies = true
    if (was.state === 'none') put(node, 'missing', null)
    else if (this.#mood === 'opening') put(node, ...openedUntold(was))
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
        if (problem !== this.signals.tooDeep) throw problem
        this.#drain(floor)
      }
    }
  }
  #drain(floor: number): void {
    while (this.#path.length > floor) this.#top()
  }
  #top(): void {
    const top = this.#path.at(-1)
    if (top === undefined) return
    this.#depth = 1
    try {
      this.#work(top)
    } catch (problem) {
      if (problem !== this.signals.tooDeep) throw problem
      this.#turn.leaves(top)
      return
    }
    this.#path.pop()
    this.#finished(top)
  }
  #finished(node: CellNode): void {
    this.#turn.whole(() => {
      this.#circles.finish(node)
    })
  }
  readonly remember = (nodes: Iterable<CellNode>): void => {
    this.#cache.remember(nodes, this.#onlyExcelCells)
  }
  readonly rememberDraws = (nodes: Iterable<CellNode>): void => {
    this.#cache.rememberDraws(nodes, (node) => this.#blocks.has(node) || this.#cramped.has(node))
  }
}
