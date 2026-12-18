import { elementsOf, type Element } from '@office/ooxml'
import type { DocReader } from './doc.ts'
import type { BlockId } from './ids.ts'
import type { Neighbours, Step } from './steps.ts'
import { idOf } from './tree.ts'

type Placing = Extract<Step, { readonly kind: 'put' | 'move' }>
const farthest = 8
const named = (doc: DocReader, inside: BlockId): readonly BlockId[] => elementsOf(doc.find(inside) ?? (doc.body.id === inside ? doc.body.container : { name: '', attributes: {}, children: [] })).flatMap((e: Element) => (e.name === 'w:sectPr' ? [] : idOf(e) ?? []))

export function withNeighbours(doc: DocReader, steps: readonly Step[]): readonly Step[] {
  const leaving = new Set(steps.flatMap((s) => (s.kind === 'take' || s.kind === 'move' ? s.ids : [])))
  return steps.map((step) => {
    if ((step.kind !== 'put' && step.kind !== 'move') || step.after === null) return step
    const all = named(doc, step.inside), at = all.indexOf(step.after)
    if (at < 0) return step
    const before = all.slice(0, at).filter((id) => !leaving.has(id)).slice(-farthest), after = all.slice(at + 1).filter((id) => !leaving.has(id)), near: Neighbours = { before, after: after.slice(0, farthest), ...(after.length <= farthest ? { last: true } : {}) }
    return { ...step, near }
  })
}
export function afterNow(doc: DocReader, step: Placing): BlockId | null | undefined {
  if (step.after === null || doc.storyOf(step.after) !== undefined) return step.after
  if (step.near === undefined) return undefined
  const moving = new Set(step.kind === 'move' ? step.ids : []), all = named(doc, step.inside).filter((id) => !moving.has(id)), places = [...step.near.before, ...step.near.after].map((id) => all.indexOf(id)).filter((at) => at >= 0)
  if (places.some((at, i) => at < (places[i - 1] ?? -1))) return undefined
  const next = step.near.after.map((id) => all.indexOf(id)).find((at) => at >= 0) ?? (step.near.last === true ? all.length : undefined)
  return next === undefined ? undefined : all[next - 1] ?? null
}
