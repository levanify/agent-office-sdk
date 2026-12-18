import { Margin, type Comment, type PictureCutter } from '@office/draw'
import { nothingToHide, opensOutside, typeStays } from '../model/clean-tree.ts'
import { Doc, type DocReader } from '../model/doc.ts'
import { cleanParts } from './clean-copy.ts'

export function hidesNothing(doc: DocReader): boolean {
  return doc.stories.every((story) => {
    const known = new Set((doc.part(story.path)?.relations ?? []).filter((r) => (r.external ? opensOutside(r) : typeStays(doc.part(r.target)?.type))).map((r) => r.id))
    return story.blocks.every((b) => nothingToHide(doc, b, known))
  })
}
export function shownDoc(doc: DocReader, comments: readonly Comment[], cut?: PictureCutter): Doc {
  const trees = new Map(doc.paths.flatMap((path) => { const tree = doc.tree(path); return tree === undefined ? [] : [[path, tree] as const] })), { links, sources } = doc.margin
  return new Doc({ title: doc.title, savedTitle: doc.title, main: doc.main, parts: cleanParts(doc, trees, 'screen', cut), originals: new Map(), margin: new Margin({ links, sources, comments }) })
}
