import { showsPictureOrHides } from '@office/draw'
import { elementsOf, everyElement, type Element } from '@office/ooxml'
import { readSpot } from './address.ts'
import { nothingToHide, opensOutside, settingStays, typeStays } from './clean-tree.ts'
import type { DocReader } from './doc.ts'
import type { BlockId } from './ids.ts'
import { isReached, noteMarks } from './reached-stories.ts'
import { keyOf, readKept, type Step } from './steps.ts'
import { idsIn } from './story.ts'
import { idOf } from './tree.ts'

const vanishes = (e: Element): boolean => [...everyElement(e)].some((x) => x.name === 'w:vanish')
const edges: ReadonlySet<string> = new Set(['w:headerReference', 'w:footerReference']), marks: ReadonlySet<string> = new Set(['w:footnoteReference', 'w:endnoteReference'])
const named = (blocks: readonly Element[]): ReadonlySet<string> => new Set(blocks.flatMap((b) => [...everyElement(b)]).flatMap((e) => [...(marks.has(e.name) ? [`${e.name} ${e.attributes['w:id'] ?? ''}`] : []), ...Object.entries(e.attributes).flatMap(([name, value]) => (name.startsWith('r:') ? [`${edges.has(e.name) ? 'edge' : 'relation'} ${value}`] : []))]))
const notesIn = (blocks: readonly Element[]): readonly string[] => blocks.flatMap((b) => [...everyElement(b)]).flatMap((e) => { const mark = noteMarks.get(e.name); return mark === undefined ? [] : [`${mark} ${e.attributes['w:id'] ?? ''}`] })
function usesTheSame(doc: DocReader, steps: readonly Step[]): boolean {
  const there = steps.flatMap((s) => (s.kind === 'instead' ? [s.of] : s.kind === 'take' ? s.ids : [])).flatMap((id) => doc.find(id) ?? []), next = steps.flatMap((s) => (s.kind === 'instead' ? [doc.treeOf(s)] : s.kind === 'put' ? elementsOf(doc.treeOf(s)) : s.kind === 'part' && s.part?.xml !== undefined ? [readKept(s.part.xml)] : []))
  const before = named(there), after = named(next), brought = new Set([...notesIn(next), ...steps.flatMap((s) => (s.kind === 'relation' && s.to !== null ? [`edge ${s.id}`, `relation ${s.id}`] : []))]), taken = new Set(notesIn(there))
  const stay = new Set(next.flatMap(idsIn)), gone = new Set(there.flatMap(idsIn).filter((id) => !stay.has(id))), released = new Set(steps.flatMap((s) => ((s.kind === 'link' && s.link === null) || (s.kind === 'source' && s.source === null) ? [String(s.id)] : [])))
  return [...after].every((x) => before.has(x) || brought.has(x)) && [...before].every((x) => after.has(x) || x.startsWith('relation ') || taken.has(x)) &&
    [...doc.margin.links, ...doc.margin.sources].every((x) => { const block = readSpot(x.at)?.block; return block === undefined || !gone.has(block) || released.has(x.id) })
}
const textOfPart = /\.(header|footer|footnotes|endnotes)\+xml$/

export function shownToAll(doc: DocReader, steps: readonly Step[]): boolean {
  const added = new Map(steps.flatMap((s) => (s.kind === 'part' && s.part !== null ? [[String(s.path), String(s.part.type)] as const] : []))), gone = new Set(steps.flatMap((s) => (s.kind === 'part' && s.part === null ? [String(s.path)] : [])))
  const inUse = (target: string): boolean => doc.paths.some((path) => doc.part(path)?.relations.some((r) => !r.external && r.target === target) === true)
  const stays = (r: { readonly type: string; readonly target: string; readonly external: boolean }): boolean => (r.external ? opensOutside(r) : typeStays(added.get(r.target) ?? (gone.has(r.target) || !inUse(r.target) ? undefined : doc.part(r.target)?.type)))
  const relations = (path: string): ReadonlySet<string> => new Set([
    ...(doc.part(path)?.relations ?? []).filter(stays).map((r) => r.id), ...steps.flatMap((s) => (s.kind === 'relation' && s.path === path && s.to !== null && stays(s.to) ? [String(s.id)] : s.kind === 'part' && s.path === path ? (s.part?.relations ?? []).filter(stays).map((r) => String(r.id)) : [])),
  ])
  const known = new Map<string, ReadonlySet<string>>()
  const open = (path: string, e: Element): boolean => { const ids = known.get(path) ?? relations(path); known.set(path, ids); return nothingToHide(doc, e, ids) && ![...everyElement(e)].some(showsPictureOrHides) }
  const seen = new Set<string>(), made = new Set<string>()
  const beside = (id: BlockId): boolean => {
    const story = doc.storyOf(id)
    if (story === undefined) return made.has(id)
    if (!isReached(doc, id, (b) => open(doc.main, b))) return false
    return (id === story.id ? story.blocks.slice(0, 2) : story.around(id)).every((b) => { const key = idOf(b) ?? ''; if (seen.has(key)) return true; seen.add(key); return open(story.path, b) })
  }
  const pathOf = (id: BlockId): string => doc.storyOf(id)?.path ?? doc.main
  const make = (path: string, blocks: readonly Element[]): boolean => { for (const b of blocks) for (const id of idsIn(b)) made.add(id); return blocks.every((b) => open(path, b)) }
  const holds = (at: string): boolean => { const block = readSpot(at)?.block; return block !== undefined && (made.has(block) || beside(block)) }
  const isShown = (step: Step): boolean => {
    switch (step.kind) {
      case 'instead': return beside(step.of) && make(pathOf(step.of), [doc.treeOf(step)])
      case 'take': return step.ids.every(beside)
      case 'move': return beside(step.after ?? step.inside) && beside(step.inside) && step.ids.every((id) => beside(id) && pathOf(id) === pathOf(step.inside))
      case 'put': return beside(step.after ?? step.inside) && beside(step.inside) && make(pathOf(step.inside), elementsOf(doc.treeOf(step)))
      case 'part': return step.part === null ? step.shared === undefined : (typeStays(step.part.type) && step.part.relations.every(stays) && step.part.xml !== undefined && ( textOfPart.test(step.part.type) ? make(step.path, [readKept(step.part.xml)]) : !vanishes(readKept(step.part.xml))))
      case 'relation': return (step.to === null ? step.shared === undefined : stays(step.to)) && (added.has(step.path) || typeStays(doc.part(step.path)?.type))
      case 'slot': {
        if (step.xml === null && step.shared !== undefined) return false
        const tree = doc.tree(step.path), old = tree === undefined ? undefined : elementsOf(tree).find((e) => keyOf(e) === step.key), next = step.xml === null ? undefined : readKept(step.xml)
        return typeStays(doc.part(step.path)?.type) && (step.path !== doc.related('settings') || (settingStays(step.key) && step.key !== 'w:evenAndOddHeaders')) && [old, next, step.path === doc.related('styles') ? tree : undefined].every((e) => e === undefined || !vanishes(e))
      }
      case 'link': return step.link === null || holds(step.link.at)
      case 'source': return step.source === null || holds(step.source.at)
      case 'anchor': return holds(step.at)
      case 'carry': return beside(step.block)
      case 'title': return true
      case 'chart': return false
    }
  }
  return usesTheSame(doc, steps) && steps.every(isShown)
}
