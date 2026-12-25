import type { Calculation } from '../model/workbook.ts'
import { sameScalar } from './agreeing.ts'
import { steps, type CellNode } from './cell-node.ts'
import { type Before, old, put, type SavedAnswers } from './saved-answers.ts'
const negligible = 1e-13

function gap(node: CellNode, was: Before | undefined): number {
  if (
    was === undefined ||
    (was.state === 'missing' || was.state === 'out_of_date' || was.state === 'may_be_old') === node.usable
  )
    return Number.POSITIVE_INFINITY
  if (typeof node.value === 'number')
    return typeof was.value === 'number'
      ? Math.abs(node.value - was.value)
      : was.value === null
        ? Math.abs(node.value)
        : Number.POSITIVE_INFINITY
  return sameScalar(node.value, was.value) ? 0 : Number.POSITIVE_INFINITY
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

function change(members: readonly CellNode[], last: ReadonlyMap<CellNode, Before>): number {
  let highest = 0
  for (const m of members) highest = Math.max(highest, gap(m, last.get(m)))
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
export function iterate(
  members: readonly CellNode[],
  before: ReadonlyMap<CellNode, Before>,
  settings: Calculation,
  quiet: boolean,
  again: (node: CellNode) => void,
): void {
  newOnesFirst(members, before, again)
  let rounds = 1,
    residual = change(members, before)
  const stable = quiet && residual < settings.loopChange && members.every((m) => before.get(m)?.state !== 'none')
  while (rounds < settings.loopCount && residual >= settings.loopChange) {
    const last = new Map(members.map((m) => [m, { state: m.state, value: m.value, relies: m.relies }]))
    for (const member of members) again(member)
    residual = change(members, last)
    rounds++
  }
  const restore = stable || members.every((m) => still(m, before.get(m)))
  const report: NonNullable<CellNode['iteration']> = {
    state: residual < settings.loopChange ? 'converged' : 'limit',
    rounds,
    ...(Number.isFinite(residual) ? { residual } : {}),
  }
  for (const m of members) {
    const was = before.get(m)
    if (restore && was !== undefined) m.value = was.value
    m.iteration = report
  }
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
