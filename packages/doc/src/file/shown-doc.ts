import { Schema } from 'effect'
import { Margin, type Comment, type PictureCutter } from '@office/draw'
import type { Element } from '@office/ooxml'
import { Doc, type DocReader } from '../model/doc.ts'
import { PartPath } from '../model/ids.ts'
import { cleanCopy } from './clean-copy.ts'
import { pathForAll } from './names-in-copies.ts'
import { shownAnchor } from './shown-anchors.ts'

export interface ShownDoc {
  readonly doc: Doc
  readonly uncut: ReadonlySet<string>
}
export interface ShownFor {
  readonly comments: boolean
  readonly cut?: PictureCutter | undefined
  readonly title?: string | undefined
}
const treesOf = (doc: DocReader): ReadonlyMap<string, Element> =>
  new Map(
    doc.paths.flatMap((path) => {
      const tree = doc.tree(path)
      return tree === undefined ? [] : [[path, tree] as const]
    }),
  )
export function shownDoc(doc: DocReader, { comments, cut, title = doc.title }: ShownFor): ShownDoc {
  const { parts, uncut } = cleanCopy(doc, treesOf(doc), { use: 'screen', cut, title }),
    shown = new Doc({
      title,
      savedTitle: title,
      main: Schema.decodeUnknownSync(PartPath)(pathForAll(doc.main)),
      parts,
      originals: new Map(),
      margin: new Margin(),
    })
  const kept = <T extends { readonly at: Comment['at'] }>(
    all: readonly T[],
    whole: 'every word' | 'some words' = 'every word',
  ): readonly T[] =>
    all.flatMap((x) => {
      const at = shownAnchor(doc, shown, x.at, whole)
      return at === undefined ? [] : [at === x.at ? x : { ...x, at }]
    })
  for (const link of kept(doc.margin.links)) shown.margin.putLink(link.id, link)
  for (const source of kept(doc.margin.sources)) shown.margin.putSource(source.id, source)
  for (const comment of comments ? kept(doc.margin.comments, 'some words') : [])
    shown.margin.putComment(comment.id, comment)
  return { doc: shown, uncut }
}
