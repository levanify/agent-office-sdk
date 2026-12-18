import { pairLines, type LineToMatch } from '@office/core'
import { elementsOf, type Element } from '@office/ooxml'
import { cleanParts } from '../file/clean-copy.ts'
import { withoutLooseNotes } from '../file/loose-notes.ts'
import type { DocReader } from '../model/doc.ts'
import type { BlockId } from '../model/ids.ts'
import { readInline } from '../model/inline.ts'
import { treeIn } from '../model/parts.ts'
import { idOf } from '../model/tree.ts'

const counts = /^w:(document|body|hdr|ftr|footnotes|endnotes|footnote|endnote|p|tbl|tr|tc|tblGrid|gridCol|sdt|sdtContent|customXml|ins|del|moveFrom|moveTo|sectPr)$/
const partsOf = (e: Element): readonly Element[] => (e.name === 'w:p' ? [] : elementsOf(e).filter((c) => counts.test(c.name)))
const textIn = (e: Element): string => (e.name === 'w:p' ? readInline(e).text : partsOf(e).map(textIn).join('\n'))
const line = (e: Element): LineToMatch => { const text = textIn(e); return { print: `${e.name} ${text}`, words: [e.name, ...text.split(/\s+/).filter((w) => w !== '')] } }

interface Paired { readonly ids: Map<BlockId, BlockId>; missed: number }
function pair(mine: Element, gave: Element, out: Paired): void {
  const a = idOf(mine), b = idOf(gave), old = partsOf(mine), now = partsOf(gave)
  if (a !== undefined && b !== undefined) out.ids.set(b, a)
  if (old.length === now.length && old.every((e, i) => e.name === now[i]?.name)) { for (const [i, e] of old.entries()) { const other = now[i]; if (other !== undefined) pair(e, other, out) } return }
  out.missed += Math.max(1, Math.abs(old.length - now.length))
  const { oldOf } = pairLines(old.map(line), now.map(line))
  for (const [j, e] of now.entries()) { const i = oldOf[j], other = i === undefined ? undefined : old[i]; if (other?.name === e.name) pair(other, e, out) }
}
function pairedIn(trees: ReadonlyMap<string, Element>, gave: DocReader): Paired {
  const out: Paired = { ids: new Map(), missed: 0 }
  for (const story of gave.stories) { const mine = trees.get(story.path); if (mine === undefined) out.missed++; else pair(mine, story.tree, out) }
  return out
}
export interface Given { readonly mineOf: ReadonlyMap<BlockId, BlockId>; readonly clean: boolean }
export function givenPlaces(mine: DocReader, gave: DocReader): Given {
  const trees = new Map(mine.stories.map((s) => [String(s.path), s.tree])), full = pairedIn(withoutLooseNotes(mine, trees), gave), differs = full.missed > 0 || gave.stories.some((s) => textIn(s.tree) !== textIn(trees.get(s.path) ?? s.tree))
  if (!differs) return { mineOf: full.ids, clean: false }
  const clean = pairedIn(new Map([...cleanParts(mine, trees)].flatMap(([path, part]) => { const tree = treeIn(part); return tree === undefined ? [] : [[path, tree] as const] })), gave)
  return clean.missed <= full.missed ? { mineOf: clean.ids, clean: true } : { mineOf: full.ids, clean: false }
}
