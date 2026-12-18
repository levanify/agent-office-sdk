import { elementsOf, everyElement, type Element } from '@office/ooxml'
import { isUnusedEdge } from './clean-tree.ts'
import type { DocReader } from './doc.ts'
import type { BlockId } from './ids.ts'

export const noteMarks: ReadonlyMap<string, string> = new Map([['w:footnote', 'w:footnoteReference'], ['w:endnote', 'w:endnoteReference']])
export function isReached(doc: DocReader, id: BlockId, isOpen: (block: Element) => boolean): boolean {
  const story = doc.storyOf(id)
  if (story === undefined || story.path === doc.main) return true
  if (story.container.name === 'w:hdr' || story.container.name === 'w:ftr') return doc.sections.some((s) => elementsOf(s.properties).some((e) => !isUnusedEdge(doc, e) && doc.relation(doc.main, e.attributes['r:id'])?.target === story.path))
  const note = story.pathTo(id).find((e) => noteMarks.has(e.name))
  if (note === undefined || note.attributes['w:type'] !== undefined) return true
  const mark = noteMarks.get(note.name), points = (e: Element): boolean => e.name === mark && e.attributes['w:id'] === note.attributes['w:id']
  return doc.stories.filter((s) => s.path === doc.main).some((s) => s.blocks.some((b) => [...everyElement(b)].some(points) && isOpen(b)))
}
