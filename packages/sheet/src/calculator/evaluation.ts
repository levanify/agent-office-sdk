import type { Scalar } from '../model/cell.ts'
import type { Calculation, OfferedResult } from '../model/workbook.ts'
import { Block, Range, failures, type Value } from '../values/value.ts'
import { sameScalar } from './agreeing.ts'
import { steps, type CellNode, type State } from './cell-node.ts'
import type { Desktop } from './desktop.ts'
import type { Reads } from './reads.ts'

export interface Before { readonly state: State; readonly value: Scalar; readonly relies: boolean }
interface Answer { readonly reads: string; readonly state: State; readonly value: Scalar }
export type Mood = 'opening' | 'rebuilding' | 'editing'
class Signal extends Error { readonly kind = 'signal' }
const deepest = 1_600, eachCell = 4, eachBracket = 2, negligible = 1e-13, usualWork = 10_000_000, smallWork = 1_000

export class Evaluation {
  readonly onlyExcel = new Signal('Only Excel can work this out')
  readonly #unanswered = new Signal('This uses a cell that has no current answer')
  readonly #tooMuch = new Signal('This takes more work than there is time for')
  readonly noDay = new Signal('Nobody has said what day it is')
  readonly noDraw = new Signal('This random number stays as it is')
  readonly #tooDeep = new Signal('This has to be taken apart first')
  readonly #blocks = new Map<CellNode, Block>()
  readonly #cramped = new Map<CellNode, Block>()
  readonly #answers = new Map<string, Answer>()
  readonly #offered = new Map<string, Omit<OfferedResult, 'sheet' | 'row' | 'column'>>()
  readonly #drawn = new Map<string, Answer>()
  readonly #onlyExcelCells = new Set<CellNode>()
  readonly #loops = new Set<CellNode>()
  readonly #cut = new Set<CellNode>()
  #given: ReadonlyMap<CellNode, Scalar> = new Map()
  #starts: ReadonlyMap<CellNode, Scalar> = new Map()
  #desk: Desktop | undefined
  #settings: Calculation
  #path: CellNode[] = []
  #stack: CellNode[] = []
  #was = new Map<CellNode, Before>()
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
  constructor(settings: Calculation) { this.#settings = settings }
  get current(): CellNode | undefined { return this.#current }
  get loops(): ReadonlySet<CellNode> { return this.#loops }
  get onlyExcelCells(): ReadonlySet<CellNode> { return this.#onlyExcelCells }
  readonly blockOf = (node: CellNode): Block | undefined => this.#blocks.get(node)
  readonly crampedOf = (node: CellNode): Block | undefined => this.#cramped.get(node)
  readonly drop = (node: CellNode): void => { this.#blocks.delete(node); this.#cramped.delete(node); this.#onlyExcelCells.delete(node); this.#loops.delete(node); node.unwatch() }
  get round(): number { return this.#round }
  readonly sitAt = (desk: Desktop, reads: Reads): void => { this.#desk = desk; this.#reads = reads }
  readonly begin = (mood: Mood, settings: Calculation, quietLoops: boolean, draws = false): void => { this.#mood = mood; this.#draws = draws; this.#settings = settings; this.#quietLoops = quietLoops; this.#was = new Map(); this.#round++ }
  get given(): ReadonlyMap<CellNode, Scalar> { return this.#given }
  set given(next: ReadonlyMap<CellNode, Scalar>) { this.#given = next }
  set starts(next: ReadonlyMap<CellNode, Scalar>) { this.#starts = next }
  readonly recall = (was: ReadonlyMap<CellNode, Before>): void => { this.#was = new Map(was) }
  get unfinished(): boolean { return this.#cut.size > 0 }
  readonly workAtMost = (work = usualWork): void => { this.#together = work; this.#cut.clear() }
  readonly spend = (work: number): void => { this.#left -= work; if (this.#left < 0) throw this.#tooMuch }
  readonly forgetAnswer = (node: CellNode): void => { this.#answers.delete(node.name) }
  readonly finish = (node: CellNode): void => { if (node.step === steps.waiting) this.#compute(node) }
  readonly attempt = (look: () => Value): Value | undefined => {
    const before = this.#left
    this.#left = Math.max(smallWork, this.#together)
    try { return look() } catch (problem) { if (problem === this.onlyExcel || problem === this.#tooMuch || problem === this.#unanswered || problem === this.noDay || problem === this.noDraw) return undefined; throw problem } finally { this.#left = before }
  }
  readonly forget = (): void => { this.#blocks.clear(); this.#cramped.clear(); this.#onlyExcelCells.clear(); this.#loops.clear(); this.#given = new Map(); this.#path = []; this.#stack = [] }
  get before(): ReadonlyMap<CellNode, Before> { return this.#was }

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
      if (node.step !== steps.done) { if (node.low < user.low) user.low = node.low; if (node === user) user.looped = true }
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
    this.#stack.push(node)
    if (this.#was.has(node)) return
    this.#was.set(node, { state: node.state, value: node.value, relies: node.relies })
    const start = this.#starts.get(node)
    if (start !== undefined) node.value = start
  }
  #compute(node: CellNode): void {
    this.#enter(node)
    if (this.#depth >= deepest) throw this.#tooDeep
    const user = this.#current, weight = weightOf(node)
    this.#depth += weight
    this.#work(node)
    this.#depth -= weight
    this.#current = user
    this.#path.pop()
    this.#finish(node)
    this.#current = user
  }
  #work(node: CellNode): void {
    this.#current = node
    node.relies = false
    this.#loops.delete(node)
    if (node.kind === 'spilling') this.#cramped.delete(node)
    if (node.watching !== undefined) node.unwatch()
    this.#desk?.startCell()
    const before = this.#left, may = Math.max(smallWork, this.#together)
    this.#left = may
    try {
      const value = this.#result(node)
      node.value = value === 0 ? 0 : typeof value === 'number' && !Number.isFinite(value) ? failures.number : value
      node.state = 'calculated'
      this.#onlyExcelCells.delete(node)
    } catch (problem) {
      if (problem === this.onlyExcel) this.#askExcel(node)
      else if (problem === this.#tooMuch) this.#leaveOff(node)
      else if (problem === this.#unanswered) this.#cannotTell(node)
      else if (problem === this.noDay || problem === this.noDraw) this.#keepForNow(node)
      else throw problem
    } finally { this.#together -= may - Math.max(0, this.#left); this.#left = before }
  }
  #result(node: CellNode): Scalar {
    const desk = this.#desk, { program, owner } = node
    if (desk === undefined) throw new Error('Nobody sits at the desk')
    if (node.kind === 'shown') {
      if (owner === undefined) return null
      const first = this.read(owner), block = this.#blocks.get(owner), down = node.at.row - owner.at.row, right = node.at.column - owner.at.column, shown = (value: Scalar): Scalar => desk.precise(node, value ?? 0)
      if (block === undefined && this.#cut.has(owner)) throw this.#tooMuch
      if (block === undefined) return owner.kind === 'block' ? first : null
      if (owner.kind === 'spilling') return down < block.rows && right < block.columns ? shown(block.at(down, right)) : null
      const r = block.rows === 1 ? 0 : down, c = block.columns === 1 ? 0 : right
      return r < block.rows && c < block.columns ? shown(block.at(r, c)) : failures.missing
    }
    const given = node.kind === 'data table' ? this.#given.get(node) : undefined
    if (given !== undefined) { node.relies = true; return desk.precise(node, given) }
    if (program?.pattern === undefined) throw this.onlyExcel
    const value = program.pattern.run({ references: program.references, words: undefined })
    if (node.kind === 'plain') return desk.precise(node, desk.one(value) ?? 0)
    return this.#keepBlock(node, value, desk)
  }
  #keepBlock(node: CellNode, value: Value, desk: Desktop): Scalar {
    if (!(value instanceof Block || value instanceof Range && !value.single)) { this.#blocks.delete(node); return desk.precise(node, desk.one(value) ?? 0) }
    const block = desk.block(value)
    if (node.kind === 'spilling' && !desk.hasRoom(node, block)) { this.#blocks.delete(node); this.#cramped.set(node, block); return failures.spill }
    this.#blocks.set(node, block)
    return desk.precise(node, block.at(0, 0) ?? 0)
  }
  #put(node: CellNode, state: State, value: Scalar): void { node.state = state; node.value = value }
  #before(node: CellNode): Before { return this.#was.get(node) ?? { state: node.state, value: node.value, relies: node.relies } }
  readonly offer = ({ sheet, row, column, ...its }: OfferedResult): void => { const name = `${sheet}/${row}/${column}`; if (its.value === undefined) this.#answers.delete(name); else this.#offered.set(name, its) }
  readonly savedAnswer = (node: CellNode): Omit<OfferedResult, 'sheet' | 'row' | 'column'> | undefined => { const answer = this.#answers.get(node.name); return answer?.state !== 'saved' || node.state !== 'saved' ? undefined : answer }
  #takeOffered(node: CellNode): void {
    const offered = this.#offered.get(node.name)
    if (offered?.value === undefined) return
    this.#offered.delete(node.name)
    const reads = this.#reads?.fingerprint(node) ?? ''
    if (offered.reads === undefined || offered.reads === reads) this.#answers.set(node.name, { reads, state: 'saved', value: offered.value })
  }
  #askExcel(node: CellNode): void {
    const was = this.#before(node)
    this.#blocks.delete(node)
    this.#onlyExcelCells.add(node)
    this.#takeOffered(node)
    if (this.#mood === 'opening') {
      if (was.state === 'none') this.#put(node, 'missing', null)
      else this.#put(node, was.state === 'calculated' && node.kind !== 'data table' ? 'saved' : was.state, was.value)
    } else this.#put(node, ...(this.#answered(node) ?? old(was)))
    node.relies = true
  }
  #leaveOff(node: CellNode): void {
    const was = this.#before(node)
    this.#cut.add(node)
    if (this.#mood !== 'opening') { this.#cannotTell(node); return }
    this.#put(node, was.state === 'none' ? 'missing' : was.state, was.value)
    node.relies = was.relies
  }
  #answered(node: CellNode): readonly [State, Scalar] | undefined {
    const answer = this.#answers.get(node.name)
    return answer === undefined || this.#reads?.fingerprint(node) !== answer.reads ? undefined : [answer.state, answer.value]
  }
  #cannotTell(node: CellNode): void {
    const was = this.#before(node)
    this.#blocks.delete(node)
    node.relies = true
    if (was.state === 'none') this.#put(node, 'missing', null)
    else if (this.#mood === 'opening') this.#put(node, was.state === 'saved' || was.state === 'calculated' ? 'may_be_old' : was.state, was.value)
    else if (was.state === 'may_be_old' && (this.#mood === 'rebuilding' ? this.#answered(node) !== undefined : this.#reads?.inputsMoved(node) !== true)) this.#put(node, 'may_be_old', was.value)
    else this.#put(node, ...old(was))
  }
  #keepForNow(node: CellNode): void {
    const { state, value } = this.#before(node), drew = this.#mood === 'rebuilding' ? this.#drew(node) : undefined
    if (drew !== undefined) this.#put(node, drew.state, drew.value)
    else this.#put(node, ...(state === 'none' ? ['missing', null] as const : [state, value] as const))
  }
  readonly keepsDraw = (node: CellNode): boolean => {
    const { state } = this.#before(node), usable = state === 'saved' || state === 'calculated'
    return usable && (this.#mood === 'opening' || this.#mood === 'rebuilding' && !this.#draws && this.#drew(node) !== undefined)
  }
  readonly movedHere = (node: CellNode): boolean => { const was = this.#was.get(node); return was !== undefined && node.step === steps.done && (was.state !== node.state || !sameScalar(was.value, node.value)) }
  #finish(node: CellNode): void {
    if (node.low !== node.order) { node.step = steps.joined; return }
    const members: CellNode[] = []
    for (let next = this.#stack.pop(); next !== undefined; next = this.#stack.pop()) { next.step = steps.done; members.push(next); if (next === node) break }
    if (members.length > 1 || node.looped) this.#goRound(members)
  }
  #goRound(members: readonly CellNode[]): void {
    for (const m of members) this.#loops.add(m)
    if (!this.#settings.loops) { this.#leaveLoop(members); return }
    let last: ReadonlyMap<CellNode, Before> = this.#was
    if (this.#quietLoops && members.every((m) => this.#was.get(m)?.state !== 'none' && this.#gap(m, this.#was.get(m)) < this.#settings.loopChange)) { this.#goBack(members); return }
    for (let pass = 1; pass < this.#settings.loopCount; pass++) {
      if (!members.some((m) => this.#gap(m, last.get(m)) >= this.#settings.loopChange)) break
      last = new Map(members.map((m) => [m, { state: m.state, value: m.value, relies: m.relies }]))
      for (const m of members) { this.#again(m); this.#loops.add(m) }
    }
    if (members.every((m) => this.#still(m, this.#was.get(m)))) this.#goBack(members)
  }
  #goBack(members: readonly CellNode[]): void { for (const m of members) { const was = this.#was.get(m); if (was !== undefined) m.value = was.value } }
  #leaveLoop(members: readonly CellNode[]): void {
    const before = new Map(members.map((m) => [m, this.#before(m)]))
    for (const [m, was] of before) this.#put(m, was.state === 'none' ? 'missing' : was.state, was.value)
    const kept = members.map((m) => [m, this.#mood === 'opening' ? undefined : this.#answered(m)] as const), all = kept.every(([, answer]) => answer !== undefined)
    for (const [m, answer] of kept) {
      m.relies = true
      if (this.#mood !== 'opening') this.#put(m, ...(all && answer !== undefined ? answer : old({ ...this.#before(m), relies: true })))
    }
  }
  #again(node: CellNode): void {
    const floor = this.#path.length, depth = this.#depth
    for (;;) {
      this.#depth = 1
      try { this.#work(node); this.#depth = depth; return } catch (problem) { if (problem !== this.#tooDeep) throw problem; this.#drain(floor) }
    }
  }
  #drain(floor: number): void {
    for (let top = this.#path.at(-1); top !== undefined && this.#path.length > floor; top = this.#path.at(-1)) {
      this.#depth = 1
      try { this.#work(top) } catch (problem) { if (problem === this.#tooDeep) continue; throw problem }
      this.#path.pop()
      this.#finish(top)
    }
  }
  #gap(node: CellNode, was: Before | undefined): number {
    if (was === undefined || (was.state === 'missing' || was.state === 'out_of_date' || was.state === 'may_be_old') === node.usable) return Number.POSITIVE_INFINITY
    if (typeof node.value === 'number') return typeof was.value === 'number' ? Math.abs(node.value - was.value) : was.value === null ? Math.abs(node.value) : Number.POSITIVE_INFINITY
    return sameScalar(node.value, was.value) ? 0 : Number.POSITIVE_INFINITY
  }
  #still(node: CellNode, was: Before | undefined): boolean {
    return was !== undefined && was.state !== 'none' && node.usable && (sameScalar(node.value, was.value) || typeof node.value === 'number' && typeof was.value === 'number' && Math.abs(node.value - was.value) <= negligible * Math.max(Math.abs(node.value), Math.abs(was.value)))
  }
  readonly remember = (nodes: Iterable<CellNode>): void => {
    for (const node of nodes) if ((this.#onlyExcelCells.has(node) || node.relies) && (node.state === 'saved' || node.state === 'may_be_old')) this.#keepAnswer(node)
  }
  readonly rememberDraws = (nodes: Iterable<CellNode>): void => { for (const node of nodes) if (node.usable && node.step === steps.done && !this.#blocks.has(node) && !this.#cramped.has(node)) this.#drawn.set(this.#drawName(node), this.#answerOf(node)) }
  #drawName(node: CellNode): string { return `${node.name}@${this.#settings.random}` }
  #drew(node: CellNode): Answer | undefined { const drew = this.#drawn.get(this.#drawName(node)); return drew === undefined || this.#reads?.fingerprint(node) !== drew.reads ? undefined : drew }
  #keepAnswer(node: CellNode): void { this.#answers.set(node.name, this.#answerOf(node)) }
  #answerOf(node: CellNode): Answer {
    this.#current = node
    const reads = this.#reads?.fingerprint(node) ?? ''
    this.#current = undefined
    return { reads, state: node.state, value: node.value }
  }
}
const weightOf = ({ program }: CellNode): number => eachCell + eachBracket * (program?.pattern?.depth ?? 0)
function old(was: Before): readonly [State, Scalar] {
  switch (was.state) {
    case 'none': case 'missing': return ['missing', null]
    case 'may_be_old': case 'out_of_date': return ['out_of_date', was.value]
    case 'saved': return ['out_of_date', was.value]
    case 'calculated': return was.relies && (typeof was.value !== 'object' || was.value === null) ? ['out_of_date', was.value] : ['missing', null]
  }
}
