import { Margin, type Comment, type PictureCutter } from '@office/draw'
import { elementsOf, type Element } from '@office/ooxml'
import { readSpot } from '../model/address.ts'
import { nothingToHide, opensOutside, typeStays } from '../model/clean-tree.ts'
import { Doc, type DocReader } from '../model/doc.ts'
import { isReached } from '../model/reached-stories.ts'
import { cleanParts } from './clean-copy.ts'
import { withoutLooseNotes } from './loose-notes.ts'
import { placeOfComment, shownAnchor } from './shown-anchors.ts'

const treesOf = (doc: DocReader): ReadonlyMap<string, Element> => new Map(doc.paths.flatMap((path) => { const tree = doc.tree(path); return tree === undefined ? [] : [[path, tree] as const] }))
function usesEveryStory(doc: DocReader): boolean {
  const named = new Set(doc.sections.flatMap((s) => elementsOf(s.properties)).map((e) => doc.relation(doc.main, e.attributes['r:id'])?.target)), trees = treesOf(doc)
  return doc.stories.every((s) => (s.container.name !== 'w:hdr' && s.container.name !== 'w:ftr') || named.has(s.path)) && [...withoutLooseNotes(doc, trees, 'all')].every(([path, tree]) => trees.get(path) === tree)
}
const knownIn = (doc: DocReader, path: string): ReadonlySet<string> => new Set((doc.part(path)?.relations ?? []).filter((r) => (r.external ? opensOutside(r) : typeStays(doc.part(r.target)?.type))).map((r) => r.id))
export function hidesNothing(doc: DocReader): boolean {
  return usesEveryStory(doc) && [...doc.margin.links, ...doc.margin.sources].every((x) => doc.addressOf(x.at) !== undefined) && doc.stories.every((story) => { const known = knownIn(doc, story.path); return story.blocks.every((b) => nothingToHide(doc, b, known)) })
}
export function isPlainPlace(doc: DocReader, at: Comment['at']): boolean {
  const block = readSpot(at)?.block, story = block === undefined ? undefined : doc.storyOf(block)
  if (block === undefined || story === undefined || doc.addressOf(at) === undefined) return false
  const known = knownIn(doc, story.path), inMain = knownIn(doc, doc.main)
  return isReached(doc, block, (b) => nothingToHide(doc, b, inMain)) && story.around(block).every((b) => nothingToHide(doc, b, known))
}
export function shownDoc(doc: DocReader, comments: readonly Comment[], cut?: PictureCutter, title = doc.title): Doc {
  const parts = cleanParts(doc, treesOf(doc), 'screen', cut, title), start = { title, savedTitle: title, main: doc.main, parts, originals: new Map() }, shown = new Doc({ ...start, margin: new Margin() })
  const kept = <T extends { readonly at: Comment['at'] }>(all: readonly T[]): readonly T[] => all.flatMap((x) => { const at = shownAnchor(doc, shown, x.at); return at === undefined ? [] : [at === x.at ? x : { ...x, at }] })
  return new Doc({ ...start, margin: new Margin({ links: kept(doc.margin.links), sources: kept(doc.margin.sources), comments: comments.map((c) => ({ ...c, at: shownAnchor(doc, shown, c.at) ?? (doc.addressOf(c.at) === undefined ? c.at : placeOfComment(c.at)) })) }) })
}
