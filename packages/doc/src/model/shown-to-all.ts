import { elementsOf, everyElement, type Element } from '@office/ooxml'
import { nothingToHide, opensOutside, settingStays, typeStays } from './clean-tree.ts'
import type { DocReader } from './doc.ts'
import type { BlockId } from './ids.ts'
import { keyOf, readBlocks, readKept, type Step } from './steps.ts'
import { idsIn } from './story.ts'
import { idOf } from './tree.ts'

const vanishes = (e: Element): boolean => [...everyElement(e)].some((x) => x.name === 'w:vanish')
const textOfPart = /\.(header|footer|footnotes|endnotes)\+xml$/

export function shownToAll(doc: DocReader, steps: readonly Step[]): boolean {
  const added = new Map(steps.flatMap((s) => (s.kind === 'part' && s.part !== null ? [[String(s.path), String(s.part.type)] as const] : []))), gone = new Set(steps.flatMap((s) => (s.kind === 'part' && s.part === null ? [String(s.path)] : [])))
  const inUse = (target: string): boolean => doc.paths.some((path) => doc.part(path)?.relations.some((r) => !r.external && r.target === target) === true)
  const stays = (r: { readonly type: string; readonly target: string; readonly external: boolean }): boolean => (r.external ? opensOutside(r) : typeStays(added.get(r.target) ?? (gone.has(r.target) || !inUse(r.target) ? undefined : doc.part(r.target)?.type)))
  const relations = (path: string): ReadonlySet<string> => new Set([
    ...(doc.part(path)?.relations ?? []).filter(stays).map((r) => r.id), ...steps.flatMap((s) => (s.kind === 'relation' && s.path === path && s.to !== null && stays(s.to) ? [String(s.id)] : s.kind === 'part' && s.path === path ? (s.part?.relations ?? []).filter(stays).map((r) => String(r.id)) : [])),
  ])
  const known = new Map<string, ReadonlySet<string>>()
  const open = (path: string, e: Element): boolean => { const ids = known.get(path) ?? relations(path); known.set(path, ids); return nothingToHide(doc, e, ids) }
  const seen = new Set<string>(), made = new Set<string>()
  const beside = (id: BlockId): boolean => {
    const story = doc.storyOf(id)
    if (story === undefined) return made.has(id)
    const tops = story.blocks, at = id === story.id ? 0 : tops.findIndex((b) => idOf(b) === (idOf(story.pathTo(id)[0] ?? b) ?? ''))
    return tops.slice(Math.max(0, at - 1), at + 2).every((b) => { const key = idOf(b) ?? ''; if (seen.has(key)) return true; seen.add(key); return open(story.path, b) })
  }
  const pathOf = (id: BlockId): string => doc.storyOf(id)?.path ?? doc.main
  const make = (path: string, blocks: readonly Element[]): boolean => { for (const b of blocks) for (const id of idsIn(b)) made.add(id); return blocks.every((b) => open(path, b)) }
  const isShown = (step: Step): boolean => {
    switch (step.kind) {
      case 'instead': return beside(step.of) && make(pathOf(step.of), [readKept(step.xml)])
      case 'take': return step.ids.every(beside)
      case 'put': return beside(step.after ?? step.inside) && beside(step.inside) && make(pathOf(step.inside), readBlocks(step.xml))
      case 'part': return step.part === null || (typeStays(step.part.type) && step.part.relations.every(stays) && (step.part.xml === undefined ? step.part.type.startsWith('image/') : textOfPart.test(step.part.type) ? make(step.path, [readKept(step.part.xml)]) : !vanishes(readKept(step.part.xml))))
      case 'relation': return (step.to === null || stays(step.to)) && (added.has(step.path) || typeStays(doc.part(step.path)?.type))
      case 'slot': {
        const tree = doc.tree(step.path), old = tree === undefined ? undefined : elementsOf(tree).find((e) => keyOf(e) === step.key), next = step.xml === null ? undefined : readKept(step.xml)
        return typeStays(doc.part(step.path)?.type) && (step.path !== doc.related('settings') || settingStays(step.key)) && [old, next].every((e) => e === undefined || !vanishes(e))
      }
      case 'link': case 'source': case 'title': return true
    }
  }
  return steps.every(isShown)
}
