import { addAll } from '../model/extremes.ts'
import { steps, type CellNode } from './cell-node.ts'
import type { Cells } from './cells.ts'
import type { Evaluation } from './evaluation.ts'
import type { ListSize } from './kept-lists.ts'
import { isFree, roomFor } from './room.ts'

export interface Asleep {
  readonly rows: number
  readonly columns: number
  readonly count: number
}
type Woke = (owner: CellNode, followers: readonly CellNode[]) => void
export interface Keeping {
  readonly back: () => void
  readonly end: () => void
}
export class Spills {
  readonly #cells: Cells
  readonly #evaluation: Evaluation
  readonly #followers = new Map<CellNode, readonly CellNode[]>()
  readonly #asleep = new Map<CellNode, Asleep>()
  readonly #kept = new Set<Woke>()
  readonly #wanted = new Map<CellNode, { readonly rows: number; readonly columns: number }>()
  readonly #handed = new Set<CellNode>()
  constructor(cells: Cells, evaluation: Evaluation) {
    this.#cells = cells
    this.#evaluation = evaluation
  }
  adopt(owner: CellNode, followers: readonly CellNode[]): void {
    this.#followers.set(owner, followers)
    if (owner.kind === 'spilling') this.#wanted.set(owner, this.#sizeOf(owner))
  }
  adoptAsleep(owner: CellNode, asleep: Asleep): void {
    this.#asleep.set(owner, asleep)
    this.#wanted.set(owner, { rows: asleep.rows, columns: asleep.columns })
  }
  readonly asleepBy = (owner: CellNode): Asleep | undefined => this.#asleep.get(owner)
  readonly sizeOf = (owner: CellNode): { readonly rows: number; readonly columns: number } =>
    this.#asleep.get(owner) ?? this.#sizeOf(owner)
  #wake(owner: CellNode, { rows, columns }: Asleep): readonly CellNode[] {
    const { rust } = this.#cells,
      { sheet } = owner,
      found: CellNode[] = []
    this.#asleep.delete(owner)
    for (let row = owner.row; row < owner.row + rows; row++)
      for (let column = owner.column; column < owner.column + columns; column++) {
        if (rust?.isOwned({ sheet, row, column }, owner) !== true) continue
        const node = this.#cells.at(sheet, row, column)
        if (node !== undefined) found.push(node)
      }
    this.#followers.set(owner, found)
    for (const woke of this.#kept) woke(owner, found)
    return found
  }
  #sizeOf(owner: CellNode): { readonly rows: number; readonly columns: number } {
    let rows = 1,
      columns = 1
    for (const { at } of this.followersOf(owner)) {
      rows = Math.max(rows, at.row - owner.at.row + 1)
      columns = Math.max(columns, at.column - owner.at.column + 1)
    }
    return { rows, columns }
  }
  drop(owner: CellNode): readonly CellNode[] {
    const freed = this.followersOf(owner).filter((f) => f.kind === 'shown' && f.owner === owner)
    this.#release(owner, freed)
    this.#followers.delete(owner)
    this.#wanted.delete(owner)
    return freed
  }
  get owners(): Iterable<CellNode> {
    return this.#wanted.keys()
  }
  followersOf(owner: CellNode): readonly CellNode[] {
    const asleep = this.#asleep.get(owner)
    return asleep === undefined ? (this.#followers.get(owner) ?? []) : this.#wake(owner, asleep)
  }
  needing(node: CellNode): readonly CellNode[] {
    const { at } = node
    const found: CellNode[] = []
    for (const [owner, size] of this.#wanted)
      if (
        owner !== node &&
        owner.at.sheet === at.sheet &&
        at.row >= owner.at.row &&
        at.row < owner.at.row + size.rows &&
        at.column >= owner.at.column &&
        at.column < owner.at.column + size.columns
      )
        found.push(owner)
    return found
  }
  fits(owner: CellNode): boolean {
    const block = this.#evaluation.sizeOf(owner),
      asleep = this.#asleep.get(owner)
    if (asleep !== undefined && block === undefined) return false
    if (asleep !== undefined && block?.rows === asleep.rows && block.columns === asleep.columns)
      return asleep.count + 1 === block.rows * block.columns
    const all = this.followersOf(owner)
    return (
      (block === undefined ? 1 : block.rows * block.columns) === all.length + 1 &&
      all.every(
        (f) =>
          block !== undefined &&
          f.kind === 'shown' &&
          f.owner === owner &&
          f.at.row - owner.at.row < block.rows &&
          f.at.column - owner.at.column < block.columns,
      )
    )
  }
  settledSize(owner: CellNode): ListSize | undefined {
    if (this.#evaluation.crampedOf(owner) !== undefined) return undefined
    const block = this.#evaluation.sizeOf(owner),
      asleep = this.#asleep.get(owner)
    if (asleep !== undefined && (block?.rows !== asleep.rows || block.columns !== asleep.columns)) return undefined
    return this.fits(owner) ? (block ?? { rows: 1, columns: 1 }) : undefined
  }
  keep(): Keeping {
    const followers = new Map(this.#followers),
      wanted = new Map(this.#wanted),
      woken = new Map<CellNode, Pick<CellNode, 'value' | 'state'>>()
    const woke: Woke = (owner, found) => {
      followers.set(owner, found)
      for (const node of found) woken.set(node, { value: node.value, state: node.state })
    }
    this.#kept.add(woke)
    const back = (): void => {
      const moved = [...this.#followers].filter(([owner, now]) => followers.get(owner) !== now),
        back = [...followers].filter(([owner, before]) => this.#followers.get(owner) !== before)
      for (const [owner, now] of moved)
        this.#release(
          owner,
          now.filter((f) => f.kind === 'shown' && f.owner === owner),
        )
      for (const [owner, before] of back) for (const follower of before) this.#take(owner, follower)
      this.#followers.clear()
      for (const [owner, before] of followers) this.#followers.set(owner, before)
      this.#wanted.clear()
      for (const [owner, before] of wanted) this.#wanted.set(owner, before)
      for (const [node, { value, state }] of woken) {
        node.value = value
        node.state = state
      }
    }
    return { back, end: () => void this.#kept.delete(woke) }
  }
  readonly takeHanded = (): readonly CellNode[] => {
    const all = [...this.#handed]
    this.#handed.clear()
    return all
  }
  #take(owner: CellNode, follower: CellNode): void {
    this.#handed.add(follower)
    follower.kind = 'shown'
    follower.owner = owner
    owner.addUser(follower)
  }
  noteCramped(owner: CellNode): boolean {
    const cramped = this.#evaluation.crampedOf(owner)
    if (cramped !== undefined) this.#wanted.set(owner, { rows: cramped.rows, columns: cramped.columns })
    return cramped !== undefined
  }
  settle(owner: CellNode): readonly CellNode[] {
    if (owner.kind !== 'spilling') return []
    const block = this.#evaluation.sizeOf(owner)
    if (block === undefined && this.#evaluation.lacksList(owner)) return []
    if (!this.noteCramped(owner) && block === undefined) this.#wanted.delete(owner)
    if (this.fits(owner)) return []
    if (block !== undefined && !isFree(this.#cells, owner, roomFor(owner, block))) return [owner]
    const before = this.followersOf(owner),
      now: CellNode[] = [],
      moved: CellNode[] = []
    if (block !== undefined) {
      const { sheet, fromRow, fromColumn, toRow, toColumn } = roomFor(owner, block)
      for (let r = fromRow; r <= toRow; r++)
        for (let c = fromColumn; c <= toColumn; c++) {
          if (r === fromRow && c === fromColumn) continue
          const follower = this.#cells.filled(sheet, r, c)
          if (follower === undefined) continue
          now.push(follower)
          if (follower.owner === owner && follower.kind === 'shown') continue
          this.#take(owner, follower)
          moved.push(follower)
        }
      this.#wanted.set(owner, { rows: block.rows, columns: block.columns })
      this.#followers.set(owner, now)
    } else this.#followers.delete(owner)
    const kept = new Set(now),
      left = before.filter((f) => !kept.has(f) && f.kind === 'shown' && f.owner === owner)
    this.#release(owner, left)
    for (const follower of left) addAll(moved, [follower, ...this.needing(follower)])
    return moved
  }
  #release(owner: CellNode, followers: readonly CellNode[]): void {
    owner.dropUsers(new Set(followers))
    for (const follower of followers) {
      this.#handed.add(follower)
      follower.owner = undefined
      follower.kind = 'typed'
      follower.state = 'none'
      follower.value = null
      follower.step = steps.done
    }
  }
}
