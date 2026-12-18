import { idOf } from '../model/tree.ts'
import type { Comparison, Plan, Planned } from './comparison.ts'
import { foundIn, mineIds, movedTo, notThere } from './own-blocks.ts'

const partsOf = (plan: Plan): readonly Planned[] => ('parts' in plan ? plan.parts : [plan])
export function crossed(cmp: Comparison, plans: readonly Plan[]): readonly Plan[] {
  const all = plans.flatMap(partsOf), leaving = Map.groupBy(all.filter((p) => p.leaves !== undefined && /\p{L}.*\p{L}/u.test(p.leaves.text)), (p) => `${p.leaves?.path ?? ''} ${p.leaves?.text ?? ''}`), arriving = Map.groupBy(all.filter((p) => p.arrives !== undefined), (p) => `${p.arrives?.path ?? ''} ${p.arrives?.text ?? ''}`)
  const swaps = new Map<Planned, Planned | undefined>()
  for (const [key, [left, ...others]] of leaving) {
    const [made, ...more] = arriving.get(key) ?? [], from = left?.leaves, to = made?.arrives
    if (left === undefined || made === undefined || from === undefined || to === undefined || others.length + more.length > 0 || from.gave.length !== to.came.length) continue
    const ids = mineIds(cmp, from.gave)
    swaps.set(left, undefined)
    swaps.set(made, { about: left.about, run: (_making, now) => { const seat = to.seat(now), blocks = foundIn(now, ids); return seat === undefined || blocks.length < ids.length ? notThere : { steps: movedTo(cmp, now, ids, to.came, seat), asks: [] } } })
    for (const [i, c] of to.came.entries()) { const id = idOf(c), own = ids[i]; if (id !== undefined && own !== undefined) cmp.seat(id, own) }
  }
  if (swaps.size === 0) return plans
  const kept = (p: Planned): readonly Planned[] => { if (!swaps.has(p)) return [p]; const next = swaps.get(p); return next === undefined ? [] : [next] }
  return plans.flatMap((plan): readonly Plan[] => ('parts' in plan ? [{ parts: plan.parts.flatMap(kept) }] : kept(plan)))
}
