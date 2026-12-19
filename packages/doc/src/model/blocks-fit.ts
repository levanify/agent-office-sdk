import { refuse, type Refusal } from '@office/core'
import { elementsOf, everyElement, type Element } from '@office/ooxml'
import { readSpot } from './address.ts'
import type { DocReader } from './doc.ts'
import type { Step } from './steps.ts'
import { idsIn } from './story.ts'
import { idOf } from './tree.ts'

type Unfit = 'link' | 'note' | 'comment' | 'section'
const says: Readonly<Record<Unfit, string>> = {
  link: 'A block with a picture or a link cannot move between the text and a header. Add it there again', note: 'A block with a footnote cannot stand outside the text',
  comment: 'A header or a footer cannot have comments. Remove the comment first', section: 'A section cannot end outside the text',
}
const notes: ReadonlySet<string> = new Set(['w:footnoteReference', 'w:endnoteReference'])
const isEdgeAt = (doc: DocReader, path: string): boolean => { const name = doc.story(path)?.container.name; return name === 'w:hdr' || name === 'w:ftr' }
interface Reached { readonly path: string; readonly isThere: (path: string, relation: string) => boolean }

function unfitIn(doc: DocReader, e: Element, { path, isThere }: Reached): ReadonlySet<Unfit> {
  const out = new Set<Unfit>(), isEdge = isEdgeAt(doc, path)
  for (const x of everyElement(e)) {
    for (const name in x.attributes) if (name.startsWith('r:') && !isThere(path, x.attributes[name] ?? '')) out.add('link')
    if (path === doc.main) continue
    if (notes.has(x.name)) out.add('note')
    if (x.name === 'w:sectPr') out.add('section')
    if (isEdge && x.name === 'w:commentReference') out.add('comment')
  }
  return out
}
export const whyNoComment = (doc: DocReader, at: string): string | undefined => { const spot = readSpot(at), path = spot === undefined ? undefined : doc.storyOf(spot.block)?.path; return path !== undefined && isEdgeAt(doc, path) ? 'Word has no comments in headers and footers. Write it beside the text' : undefined }
export function whyNotIn(doc: DocReader, blocks: readonly Element[], path: string, isThere: Reached['isThere'] = (from, id) => doc.relation(from, id) !== undefined): string | undefined {
  const [found] = new Set(blocks.flatMap((b) => [...unfitIn(doc, b, { path, isThere })])), inside = isEdgeAt(doc, path) && doc.margin.comments.length > 0 ? new Set<string>(blocks.flatMap(idsIn)) : undefined
  return found !== undefined ? says[found] : inside !== undefined && doc.margin.comments.some((c) => inside.has(readSpot(c.at)?.block ?? '')) ? says.comment : undefined
}
export function whyNotThere(doc: DocReader, steps: readonly Step[]): Refusal<'changed_since'> | undefined {
  const brought = new Set(steps.flatMap((s) => (s.kind === 'relation' && s.to !== null ? [`${s.path} ${s.id}`] : s.kind === 'part' && s.part !== null ? s.part.relations.map((r) => `${s.path} ${r.id}`) : [])))
  const isThere = (path: string, id: string): boolean => brought.has(`${path} ${id}`) || doc.relation(path, id) !== undefined
  const homes = new Map<string, string>(), now = new Map<string, Element>(), pathOf = (id: string, otherwise: string | undefined): string => homes.get(id) ?? otherwise ?? doc.main
  for (const step of steps) {
    if (step.kind === 'part' && step.part?.xml !== undefined) homes.set(idOf(doc.treeOf({ xml: step.part.xml })) ?? '', step.path)
    else if (step.kind === 'instead') {
      const before = doc.find(step.of), path = pathOf(step.of, doc.storyOf(step.of)?.path), next = doc.treeOf(step), had = before === undefined ? undefined : unfitIn(doc, before, { path, isThere })
      now.set(step.of, next)
      for (const unfit of unfitIn(doc, next, { path, isThere })) if (had?.has(unfit) !== true) return refuse('changed_since', says[unfit])
    } else if (step.kind === 'put') {
      const path = pathOf(step.inside, doc.storyOf(step.inside)?.path), blocks = elementsOf(doc.treeOf(step)), [unfit] = blocks.flatMap((b) => [...unfitIn(doc, b, { path, isThere })].filter((x) => x !== 'comment'))
      for (const id of blocks.flatMap(idsIn)) homes.set(id, path)
      if (unfit !== undefined) return refuse('changed_since', says[unfit])
    } else if (step.kind === 'move') {
      const path = pathOf(step.inside, doc.storyOf(step.inside)?.path), from = step.ids.filter((id) => pathOf(id, doc.storyOf(id)?.path) !== path), blocks = from.flatMap((id) => now.get(id) ?? doc.find(id) ?? []), why = whyNotIn(doc, blocks, path, isThere)
      for (const id of blocks.flatMap((b) => [idOf(b) ?? '', ...idsIn(b)])) homes.set(id, path)
      if (why !== undefined) return refuse('changed_since', why)
    }
  }
  return undefined
}
