import { Margin, type Comment, type PictureCutter } from '@office/draw'
import type { Element } from '@office/ooxml'
import { Doc, type DocReader } from '../model/doc.ts'
import { cleanParts } from './clean-copy.ts'
import { pathForAll } from './names-in-copies.ts'
import { PartPath } from '../model/ids.ts'
import { shownAnchor } from './shown-anchors.ts'

const treesOf = (doc: DocReader): ReadonlyMap<string, Element> => new Map(doc.paths.flatMap((path) => { const tree = doc.tree(path); return tree === undefined ? [] : [[path, tree] as const] }))
export function shownDoc(doc: DocReader, comments: readonly Comment[], cut?: PictureCutter, title = doc.title): Doc {
  const start = { title, savedTitle: title, main: PartPath.parse(pathForAll(doc.main)), parts: cleanParts(doc, treesOf(doc), 'screen', cut, title), originals: new Map() }, shown = new Doc({ ...start, margin: new Margin() })
  const kept = <T extends { readonly at: Comment['at'] }>(all: readonly T[]): readonly T[] => all.flatMap((x) => { const at = shownAnchor(doc, shown, x.at); return at === undefined ? [] : [at === x.at ? x : { ...x, at }] })
  return new Doc({ ...start, margin: new Margin({ links: kept(doc.margin.links), sources: kept(doc.margin.sources), comments: kept(comments) }) })
}
