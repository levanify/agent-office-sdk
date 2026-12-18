import { isRefusal } from '@office/core'
import { elementsOf, type Element } from '@office/ooxml'
import { removing, wholeBlocks } from '../model/block-steps.ts'
import type { DocReader } from '../model/doc.ts'
import { flowing } from '../model/flow.ts'
import type { BlockId } from '../model/ids.ts'
import type { Step } from '../model/steps.ts'
import { lostLinks, putting, seatAfter, type Seat } from '../model/targets.ts'
import { idOf } from '../model/tree.ts'
import { Carried } from './carried.ts'
import type { Comparison, Crossing, Plan, Planned, Where } from './comparison.ts'
import { asksFor, foundIn, mineIds, movedTo, notThere, tellTwins } from './own-blocks.ts'
import { matched, unitsOf, type Arrival, type Matching, type Met, type Unit } from './matched-blocks.ts'
import { paragraphChange, sectionIn } from './paragraph-changes.ts'
import { cannot, patched } from './paragraph-patch.ts'
import { tablePlans } from './table-plans.ts'

const blocksOf = (units: readonly Unit[]): readonly Element[] => units.flatMap((u) => u.blocks)
export const matchingOf = (cmp: Pick<Comparison, 'gave' | 'came'>, where: Pick<Where, 'gave' | 'came'>, g: Element, c: Element): Matching => matched(unitsOf(cmp.gave, where.gave, elementsOf(g)), unitsOf(cmp.came, where.came, elementsOf(c)))

function seatBehind(now: DocReader, inside: BlockId, behind: BlockId | undefined): Seat | undefined {
  if (behind === undefined) return { inside, after: null }
  const story = now.storyOf(behind), path = story?.pathTo(behind) ?? [], top = path[path.findIndex((e) => idOf(e) === inside) + 1], last = top === undefined ? undefined : [...flowing([top])].at(-1), after = top === undefined ? undefined : idOf(top)
  if (after !== undefined && last !== undefined && idOf(last) === behind) return { inside, after }
  const seat = seatAfter(now, behind)
  return isRefusal(seat) ? undefined : seat
}
export function takeAway(now: DocReader, ids: readonly BlockId[], next: () => BlockId): readonly Step[] {
  const found = ids.flatMap((id) => { const e = now.find(id); return e === undefined ? [] : [{ id, element: e, spot: { block: id } }] }), elements = found.map((f) => f.element)
  return [...lostLinks(now, elements, []), ...(elements.some((e) => sectionIn(e) !== undefined) ? [{ kind: 'take' as const, ids: wholeBlocks(now, found) }] : removing(now, found, next))]
}
const textIn = (units: readonly Unit[]): string => units.map((u) => u.line.print).join('\n')
function arrivalPlan(cmp: Comparison, where: Where, inside: BlockId, { behind, made, moved }: Arrival): Planned {
  const last = behind?.blocks.at(-1), anchor = last === undefined ? undefined : mineIds(cmp, [last]).at(-1), seat = (now: DocReader): Seat | undefined => (last !== undefined && anchor === undefined ? undefined : seatBehind(now, inside, anchor))
  if (moved !== undefined) {
    const ids = mineIds(cmp, blocksOf(moved.gave))
    return { about: ids[0] ?? inside, run: (_making, now) => { const to = seat(now), blocks = foundIn(now, ids); return to === undefined || blocks.length === 0 ? notThere : { steps: movedTo(cmp, now, ids, blocksOf(moved.came), to), asks: [] } } }
  }
  const blocks = blocksOf(made), crossing: Crossing = { text: textIn(made), path: where.gave, gave: [], came: blocks, seat }
  return { about: anchor ?? inside, arrives: crossing, run: (making, now) => { const to = seat(now); return to === undefined ? notThere : { steps: [putting(to, new Carried(cmp, making, where.came).blocks(blocks))], asks: [] } } }
}
function gonePlan(cmp: Comparison, where: Where, units: readonly Unit[]): Planned {
  const gave = blocksOf(units), ids = mineIds(cmp, gave)
  return { about: ids[0] ?? where.gave, apart: true, leaves: { text: textIn(units), path: where.gave, gave, came: [], seat: () => undefined }, run: (making, now) => { const blocks = foundIn(now, ids); return blocks.length < gave.length ? notThere : { steps: takeAway(now, ids, making.block), asks: asksFor(cmp, now, blocks) } } }
}
export function textPlans(cmp: Comparison, where: Where, gs: readonly Element[], cs: readonly Element[]): readonly Planned[] {
  const change = paragraphChange(cmp, where, gs, cs), ids = mineIds(cmp, gs)
  for (const [i, c] of cs.entries()) { const own = ids[Math.min(i, ids.length - 1)], id = idOf(c); if (own !== undefined && id !== undefined) cmp.seat(id, own) }
  if (change === undefined) return []
  if (cs.length > 1) for (const c of cs) { const id = idOf(c); if (id !== undefined) cmp.seat(id, undefined) }
  return [{ about: ids[0] ?? where.gave, ownWords: true, run: (making, now) => {
    const mine = foundIn(now, ids), made = mine.length !== gs.length ? cannot : patched(cmp, where, making, now, mine, gs, cs, change)
    return made === cannot ? 'A change to a paragraph was not taken over, because text stands there that the downloaded copy did not show' : made.outcome
  } }]
}
function metPlans(cmp: Comparison, where: Where, { gave, came, sure }: Met): readonly Plan[] {
  const gs = blocksOf(gave), cs = blocksOf(came), [g] = gs, [c] = cs, ids = mineIds(cmp, gs), [id] = ids
  if (!sure && id !== undefined && ids.some((own) => cmp.pointed.has(own))) cmp.ask({ place: cmp.mine.placeOf(id), why: 'Something is linked to this or stands on it, and Office changed it so much that we matched it by its position. Check that it is still the right one' })
  if (g === undefined || c === undefined) return []
  if (gave[0]?.field !== undefined) { if (gave[0].field !== came[0]?.field) cmp.say('The settings of a list that counts itself, such as a table of contents, were changed in Office. That was not taken over'); return [] }
  return g.name === 'w:tbl' ? tablePlans(cmp, where, g, c, containerPlans) : textPlans(cmp, where, gs, cs)
}
export function containerPlans(cmp: Comparison, where: Where, g: Element, c: Element, inside: BlockId, known?: Matching): readonly Plan[] {
  const matching = known ?? matchingOf(cmp, where, g, c), { met, gone, arrivals } = matching, changed = new Set<Element>()
  const plans = met.flatMap((m) => { const made = metPlans(cmp, where, m); if (made.length > 0) for (const b of blocksOf(m.gave)) changed.add(b); return made })
  tellTwins(cmp, matching, changed)
  return [...arrivals.map((a) => arrivalPlan(cmp, where, inside, a)).reverse(), ...plans, ...gone.map((units) => gonePlan(cmp, where, units))]
}
