import { elementsOf, type Element } from '@office/ooxml'
import type { DocReader } from './doc.ts'
import type { BlockId } from './ids.ts'
import { holderOf } from './places.ts'
import type { Neighbours, Step } from './steps.ts'
import { idOf } from './tree.ts'

type Placing = Extract<Step, { readonly kind: 'put' | 'move' }>
const farthest = 8
const nobody: ReadonlySet<BlockId> = new Set()

function nearest(all: readonly Element[], from: number, way: 1 | -1, leaving: ReadonlySet<BlockId>): readonly BlockId[] {
  const out: BlockId[] = []
  for (let at = from; at >= 0 && at < all.length && out.length <= farthest; at += way) {
    const e = all[at], id = e === undefined || e.name === 'w:sectPr' ? undefined : idOf(e)
    if (id !== undefined && !leaving.has(id)) out.push(id)
  }
  return out
}
export function neighboursAt(all: readonly Element[], from: number, to: number, leaving: ReadonlySet<BlockId> = nobody): Neighbours {
  const after = nearest(all, to, 1, leaving)
  return { before: nearest(all, from - 1, -1, leaving).slice(0, farthest).reverse(), after: after.slice(0, farthest), ...(after.length <= farthest ? { last: true } : {}) }
}
const childrenOf = (doc: DocReader, inside: BlockId): readonly Element[] => { const holder = doc.find(inside); return holder === undefined ? [] : elementsOf(holder) }

export function withNeighbours(doc: DocReader, steps: readonly Step[]): readonly Step[] {
  const leaving = new Set(steps.flatMap((s) => (s.kind === 'take' || s.kind === 'move' ? s.ids : [])))
  return steps.map((step) => {
    if ((step.kind !== 'put' && step.kind !== 'move') || step.after === null) return step
    const all = childrenOf(doc, step.inside), at = all.findIndex((e) => idOf(e) === step.after)
    return at < 0 ? step : { ...step, near: neighboursAt(all, at, at + 1, leaving) }
  })
}
export function afterNow(doc: DocReader, step: Placing): BlockId | null | undefined {
  if (step.after === null || (doc.storyOf(step.after) !== undefined && holderOf(doc, step.after) === step.inside)) return step.after
  if (step.near === undefined) return undefined
  const moving = new Set(step.kind === 'move' ? step.ids : []), all = childrenOf(doc, step.inside).flatMap((e) => { const id = e.name === 'w:sectPr' ? undefined : idOf(e); return id === undefined || moving.has(id) ? [] : [id] })
  const places = [...step.near.before, ...step.near.after].map((id) => all.indexOf(id)).filter((at) => at >= 0)
  if (places.some((at, i) => at < (places[i - 1] ?? -1))) return undefined
  const next = step.near.after.map((id) => all.indexOf(id)).find((at) => at >= 0) ?? (step.near.last === true ? all.length : undefined)
  return next === undefined ? undefined : all[next - 1] ?? null
}
