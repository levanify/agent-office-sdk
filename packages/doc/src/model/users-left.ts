import { elementsOf, type Element } from '@office/ooxml'
import type { DocReader } from './doc.ts'
import { keyOf, readBlocks, readKept, type Step } from './steps.ts'
import { gathers, namesIn, Users } from './users.ts'

interface Swap { readonly path: string; readonly before: readonly Element[]; readonly after: readonly Element[] }
function swapOf(doc: DocReader, step: Step): Swap | undefined {
  const main = doc.main, pathOf = (id: Parameters<DocReader['find']>[0]): string => doc.storyOf(id)?.path ?? main
  switch (step.kind) {
    case 'instead': { const now = doc.find(step.of); return { path: pathOf(step.of), before: now === undefined ? [] : [now], after: [readKept(step.xml)] } }
    case 'take': return { path: step.ids[0] === undefined ? main : pathOf(step.ids[0]), before: step.ids.flatMap((id) => doc.find(id) ?? []), after: [] }
    case 'put': return { path: pathOf(step.inside), before: [], after: readBlocks(step.xml) }
    case 'slot': { const tree = doc.tree(step.path); return { path: step.path, before: (tree === undefined ? [] : elementsOf(tree)).filter((e) => keyOf(e) === step.key), after: step.xml === null ? [] : [readKept(step.xml)] } }
    case 'move': case 'part': case 'relation': case 'link': case 'source': case 'anchor': case 'carry': case 'title': case 'chart': return undefined
  }
}
export function staysUsed(doc: DocReader, steps: readonly Step[]): (step: Step) => boolean {
  if (!steps.some((s) => (s.kind === 'part' && s.part === null) || (s.kind === 'slot' && s.xml === null))) return () => false
  const users = new Users(), less = new Map<string, number>(), members = new Map<string, number>()
  for (const swap of steps.flatMap((s) => swapOf(doc, s) ?? [])) {
    members.set(swap.path, (members.get(swap.path) ?? 0) + swap.before.length - swap.after.length)
    for (const [list, sign] of [[swap.before, 1], [swap.after, -1]] as const) for (const [name, count] of namesIn(list)) { const key = name.startsWith('r ') ? `${swap.path} ${name}` : name; less.set(key, (less.get(key) ?? 0) + sign * count) }
  }
  const relationStays = (path: string, id: string, shared: number): boolean => {
    const relation = doc.relation(path, id)
    return relation !== undefined && users.ofRelation(doc, path, id) - ((gathers(relation.type) ? members.get(relation.target) : less.get(`${path} r ${id}`)) ?? 0) > shared
  }
  return (step) => {
    if (!('shared' in step) || step.shared === undefined) return false
    if (step.kind === 'slot') return users.ofSlot(doc, step.key) - (less.get(step.key) ?? 0) > step.shared
    if (step.kind !== 'part') return false
    const gone = steps.filter((s) => s.kind === 'relation' && s.to === null && doc.relation(s.path, s.id)?.target === step.path && !relationStays(s.path, s.id, s.shared ?? Infinity)).length
    return users.ofPart(doc, step.path) - gone > step.shared
  }
}
