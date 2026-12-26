import type { Scalar } from '../model/cell.ts'
import type { Calculation } from '../model/workbook.ts'
import type { Block } from '../values/value.ts'
import { sameScalar } from './agreeing.ts'
import { steps, type CellNode } from './cell-node.ts'
import { type Before, old, put, type SavedAnswers } from './saved-answers.ts'
const negligible = 1e-13

function valueGap(now: Scalar, was: Scalar): number {
  if (typeof now !== 'number') return sameScalar(now, was) ? 0 : Number.POSITIVE_INFINITY
  if (typeof was === 'number') return Math.abs(now - was)
  return was === null ? Math.abs(now) : Number.POSITIVE_INFINITY
}
function listGap(now: Block | undefined, was: Block | undefined): number {
  if (now === was) return 0
  if (now === undefined || was === undefined || now.rows !== was.rows || now.columns !== was.columns)
    return Number.POSITIVE_INFINITY
  let highest = 0
  const before = was.values
  for (const [i, value] of now.values.entries()) highest = Math.max(highest, valueGap(value, before[i] ?? null))
  return highest
}
type Standing = Pick<Before, 'state' | 'value'>
function gap(node: CellNode, was: Standing | undefined): number {
  if (
    was === undefined ||
    (was.state === 'missing' || was.state === 'out_of_date' || was.state === 'may_be_old') === node.usable
  )
    return Number.POSITIVE_INFINITY
  return valueGap(node.value, was.value)
}
function still(node: CellNode, was: Before | undefined): boolean {
  return (
    was !== undefined &&
    was.state !== 'none' &&
    node.usable &&
    (sameScalar(node.value, was.value) ||
      (typeof node.value === 'number' &&
        typeof was.value === 'number' &&
        Math.abs(node.value - was.value) <= negligible * Math.max(Math.abs(node.value), Math.abs(was.value))))
  )
}

function change(members: readonly CellNode[], last: (place: number, member: CellNode) => Standing | undefined): number {
  let highest = 0
  for (const [i, m] of members.entries()) highest = Math.max(highest, gap(m, last(i, m)))
  return highest
}
function newOnesFirst(
  members: readonly CellNode[],
  before: ReadonlyMap<CellNode, Before>,
  again: (node: CellNode) => void,
): void {
  const isNew = (m: CellNode): boolean => (before.get(m)?.state ?? 'none') === 'none',
    fresh = members.filter(isNew)
  if (fresh.length === 0 || fresh.length === members.length) return
  for (const m of members) {
    const was = before.get(m)
    if (was !== undefined) put(m, was.state === 'none' ? 'missing' : was.state, was.value)
  }
  for (const m of fresh) again(m)
  for (const m of members) if (!isNew(m)) again(m)
}
interface Circle {
  readonly before: ReadonlyMap<CellNode, Before>
  readonly settings: Calculation
  readonly quiet: boolean
  readonly listOf: (node: CellNode) => Block | undefined
  readonly note: (node: CellNode) => void
  readonly again: (node: CellNode) => void
  readonly joining: () => readonly CellNode[]
}
export function iterate(
  found: readonly CellNode[],
  { before, settings, quiet, listOf, note, again, joining }: Circle,
): readonly CellNode[] {
  const joined = new Set<CellNode>(),
    own = new Set(found)
  let members = found
  newOnesFirst(members, before, again)
  let rounds = 1,
    residual = change(members, (_, m) => before.get(m))
  const stable = quiet && residual < settings.loopChange && members.every((m) => before.get(m)?.state !== 'none')
  const lists = new Map(members.flatMap((m) => (listOf(m) === undefined ? [] : [[m, listOf(m)] as const])))
  if (!stable && lists.size > 0) residual = Number.POSITIVE_INFINITY
  while (rounds < settings.loopCount && residual >= settings.loopChange) {
    const values = members.map((m) => m.value),
      states = members.map((m) => m.state),
      last = (place: number): Standing => ({ state: states[place] ?? 'none', value: values[place] ?? null })
    for (const member of members) again(member)
    residual = change(members, last)
    for (const [m, was] of lists) {
      const list = listOf(m)
      residual = Math.max(residual, listGap(list, was))
      lists.set(m, list)
    }
    let place = found.length
    for (const m of joined) if (gap(m, last(place++)) > 0) note(m)
    const more = joining().filter((m) => !own.has(m) && !joined.has(m))
    if (more.length > 0) {
      residual = Number.POSITIVE_INFINITY
      for (const m of more) {
        joined.add(m)
        if (listOf(m) !== undefined) lists.set(m, listOf(m))
      }
      members = [...found, ...joined]
    }
    rounds++
  }
  const restore = stable || members.every((m) => still(m, before.get(m)))
  const report: NonNullable<CellNode['iteration']> = {
    state: residual < settings.loopChange ? 'converged' : 'limit',
    rounds,
    ...(Number.isFinite(residual) ? { residual } : {}),
  }
  for (const m of found) note(m)
  for (const m of members) {
    const was = before.get(m)
    if (restore && was !== undefined) m.value = was.value
    m.iteration = report
  }
  return members
}
export class Closed {
  readonly #nodes: CellNode[] = []
  clear(): void {
    this.#nodes.length = 0
  }
  circleOf(node: CellNode): readonly CellNode[] | undefined {
    const nodes = this.#nodes
    nodes.push(node)
    if (node.low !== node.order) {
      node.step = steps.joined
      return undefined
    }
    let first = nodes.length - 1
    while (first > 0 && (nodes[first - 1]?.order ?? 0) > node.order) first--
    const members = nodes.splice(first)
    for (const member of members) member.step = steps.done
    return members.length > 1 || node.looped ? members : undefined
  }
}
export function leaveLoop(
  members: readonly CellNode[],
  was: ReadonlyMap<CellNode, Before>,
  cache: SavedAnswers,
  opening: boolean,
): void {
  const previous = (m: CellNode): Before => was.get(m) ?? { state: m.state, value: m.value, relies: m.relies }
  const before = new Map(members.map((m) => [m, previous(m)]))
  for (const [m, was] of before) put(m, was.state === 'none' ? 'missing' : was.state, was.value)
  const kept = members.map((m) => [m, opening ? undefined : cache.answered(m)] as const),
    all = kept.every(([, answer]) => answer !== undefined)
  for (const [m, answer] of kept) {
    m.relies = true
    if (!opening) put(m, ...(all && answer !== undefined ? answer : old({ ...previous(m), relies: true })))
  }
}
