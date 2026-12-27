import type { Scalar } from '../model/cell.ts'
import type { CellNode, State } from './cell-node.ts'
import type { Desktop } from './desktop.ts'
import type { Reads } from './reads.ts'
import { old, put, type Before, type SavedAnswers } from './saved-answers.ts'

type Kept = readonly [State, Scalar]
function openedForExcel(was: Before, isTable: boolean, isOnlyDoubted: () => boolean): Kept {
  if (was.state === 'none') return ['missing', null]
  if (isOnlyDoubted()) return ['saved', was.value]
  return [was.state === 'calculated' && !isTable ? 'saved' : was.state, was.value]
}
const openedUntold = ({ state, value }: Before): Kept => [
  state === 'saved' || state === 'calculated' ? 'may_be_old' : state,
  value,
]
export type { Before } from './saved-answers.ts'
export type Mood = 'opening' | 'rebuilding' | 'editing'
interface Now {
  readonly mood: Mood
  readonly desk: Desktop | undefined
  readonly reads: Reads | undefined
  readonly draws: boolean
  readonly dropList: (node: CellNode) => void
  readonly before: (node: CellNode) => Before
}
export class WithoutAnAnswer {
  readonly onlyExcel = new Set<CellNode>()
  readonly cut = new Set<CellNode>()
  readonly listless = new Set<CellNode>()
  readonly #cache: SavedAnswers
  readonly #now: () => Now
  constructor(cache: SavedAnswers, now: () => Now) {
    this.#cache = cache
    this.#now = now
  }
  askExcel(node: CellNode): void {
    const was = this.#now().before(node)
    this.#now().dropList(node)
    this.onlyExcel.add(node)
    this.#cache.takeOffered(node)
    const isOnlyDoubted = (): boolean => this.#now().desk?.onlyDoubted(node, was) === true
    if (this.#now().mood === 'opening') put(node, ...openedForExcel(was, node.kind === 'data table', isOnlyDoubted))
    else put(node, ...(this.#cache.answered(node) ?? old(was)))
    node.relies = true
  }
  leaveOff(node: CellNode): void {
    const was = this.#now().before(node)
    this.cut.add(node)
    this.listless.add(node)
    if (this.#now().mood === 'opening') {
      put(node, was.state === 'none' ? 'missing' : was.state, was.value)
      node.relies = was.relies
    } else this.cannotTell(node)
  }
  cannotTell(node: CellNode): void {
    const was = this.#now().before(node)
    this.#now().dropList(node)
    this.listless.add(node)
    node.relies = true
    if (was.state === 'none') put(node, 'missing', null)
    else if (this.#now().mood === 'opening') put(node, ...openedUntold(was))
    else if (
      was.state === 'may_be_old' &&
      (this.#now().mood === 'rebuilding'
        ? this.#cache.answered(node) !== undefined
        : this.#now().reads?.inputsMoved(node) !== true)
    )
      put(node, 'may_be_old', was.value)
    else put(node, ...old(was))
  }
  keepForNow(node: CellNode): void {
    const { state, value } = this.#now().before(node),
      drew = this.#now().mood === 'rebuilding' ? this.#cache.drew(node) : undefined
    if (drew !== undefined) put(node, drew.state, drew.value)
    else put(node, ...(state === 'none' ? (['missing', null] as const) : ([state, value] as const)))
  }
  keepsDraw(node: CellNode): boolean {
    const { state } = this.#now().before(node),
      usable = state === 'saved' || state === 'calculated'
    return (
      usable &&
      (this.#now().mood === 'opening' ||
        (this.#now().mood === 'rebuilding' && !this.#now().draws && this.#cache.drew(node) !== undefined))
    )
  }
}
