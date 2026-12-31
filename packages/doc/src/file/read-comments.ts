import { Schema } from 'effect'
import { CommentId, Moment, PersonId, UserText } from '@office/core'
import type { Comment } from '@office/draw'
import {
  canonicalXml,
  childrenOf,
  elementsOf,
  everyElement,
  readXml,
  textOfBytes,
  textOf,
  withAttributes,
  type Element,
} from '@office/ooxml'
import { writeSpot } from '../model/address.ts'
import { placesOfComments } from '../model/comment-marks.ts'
import type { Doc, DocReader } from '../model/doc.ts'
import { hashOf } from '../model/ids.ts'
import { relationTypes } from '../model/parts.ts'
import { isOn } from '../model/tree.ts'
import type { BlockId } from '../model/ids.ts'

export const personFor = (name: string): PersonId =>
  Schema.decodeUnknownSync(PersonId)(`u_x${hashOf(name).toString(36)}`)
export const commentFor = (number: string): CommentId =>
  Schema.decodeUnknownSync(CommentId)(`m_w${number.replace('-', 'n')}`)
export const numberOfComment = (id: string): string | undefined => /^m_w(n?\d+)$/.exec(id)?.[1]?.replace('n', '-')
export const treeOfRelated = (doc: DocReader, kind: keyof typeof relationTypes): Element | undefined => {
  const path = doc.related(kind),
    content = path === undefined ? undefined : doc.part(path)?.content
  return content === undefined
    ? undefined
    : content.kind === 'tree'
      ? content.tree
      : readXml(canonicalXml(textOfBytes(content.bytes)))
}
const textOfParagraph = (p: Element): string =>
  [...everyElement(p)]
    .map((e) => (e.name === 'w:t' ? textOf(e) : e.name === 'w:tab' ? '\t' : e.name === 'w:br' ? '\v' : ''))
    .join('')
export const textOfComment = (e: Element): string => childrenOf(e, 'w:p').map(textOfParagraph).join('\n')

export function numberedComments(root: Element | undefined): readonly Element[] {
  const all = childrenOf(root, 'w:comment'),
    used = new Set<string>()
  let last = all.reduce((most, e) => Math.max(most, Number(e.attributes['w:id'] ?? 0)), 0)
  return all.map((e) => {
    const own = e.attributes['w:id'] ?? '0',
      number = used.has(own) ? String(++last) : own
    used.add(number)
    return number === own ? e : withAttributes(e, { 'w:id': number })
  })
}
export interface FoundComment {
  readonly comment: Comment
  readonly elements: ReadonlyMap<string, Element>
}
export function commentsIn(doc: DocReader, places: ReadonlyMap<string, BlockId>): readonly Comment[] {
  const root = treeOfRelated(doc, 'comments'),
    more = treeOfRelated(doc, 'commentsExtended')
  if (root === undefined) return []
  const about = new Map((more === undefined ? [] : elementsOf(more)).map((e) => [e.attributes['w15:paraId'] ?? '', e])),
    all = numberedComments(root)
  const paragraph = (e: Element): string => childrenOf(e, 'w:p').at(-1)?.attributes['w14:paraId'] ?? '',
    byParagraph = new Map(all.map((e) => [paragraph(e), e]))
  const plain = (e: Element) => ({
    id: commentFor(e.attributes['w:id'] ?? '0'),
    by: personFor(e.attributes['w:author'] ?? ''),
    byName: Schema.decodeUnknownSync(UserText)(e.attributes['w:author'] ?? ''),
    when: Schema.decodeUnknownSync(Moment)((e.attributes['w:date'] ?? '').slice(0, 40)),
    text: Schema.decodeUnknownSync(UserText)(textOfComment(e)),
  })
  const parentOf = (e: Element): Element | undefined => {
    let here = e
    for (let steps = 0; steps < 50; steps++) {
      const id = about.get(paragraph(here))?.attributes['w15:paraIdParent'],
        up = id === undefined ? undefined : byParagraph.get(id)
      if (up === undefined) break
      here = up
    }
    return here === e ? undefined : here
  }
  const replies = new Map<Element, Element[]>(),
    first: Element[] = []
  for (const e of all) {
    const parent = parentOf(e),
      others = parent === undefined ? undefined : replies.get(parent)
    if (parent === undefined) first.push(e)
    else if (others === undefined) replies.set(parent, [e])
    else others.push(e)
  }
  return first.map((e) => {
    const number = e.attributes['w:id'] ?? '0',
      block = places.get(number) ?? doc.blocks[0]?.id ?? doc.sections[0]?.id
    return {
      ...plain(e),
      at:
        block === undefined
          ? Schema.decodeUnknownSync(UserText)('k_0')
          : writeSpot(places.has(number) ? { block, inside: `c${number}` } : { block }),
      open: !isOn(about.get(paragraph(e))?.attributes['w15:done'] ?? '0'),
      replies: (replies.get(e) ?? []).map(plain),
    }
  })
}
export function readComments(doc: Doc): void {
  if (doc.related('comments') === undefined) return
  for (const c of commentsIn(doc, placesOfComments(doc))) doc.margin.putComment(c.id, c)
}
