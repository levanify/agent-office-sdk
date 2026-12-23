import type { Comment } from '@office/draw'
import {
  bytesOfText,
  childrenOf,
  element,
  withAttributes,
  withChildren,
  writeXml,
  type Element,
  type Node,
} from '@office/ooxml'
import { placesOfComments } from '../model/comment-marks.ts'
import type { DocReader } from '../model/doc.ts'
import { hashOf } from '../model/ids.ts'
import { textNode } from '../model/inline-tree.ts'
import { rangeOf, type Mark } from '../model/marks.ts'
import { contentTypes, declared, relationTypes, type Part } from '../model/parts.ts'
import { withNamespaces } from './namespaces.ts'
import { commentsIn, numberedComments, numberOfComment, textOfComment, treeOfRelated } from './read-comments.ts'

interface CommentDetails {
  readonly kind: 'commentsIds' | 'commentsExtensible'
  readonly path: string
  readonly part: Part
}
export interface WrittenComments {
  readonly kind: 'same' | 'none' | 'new'
  readonly comments?: Part
  readonly extended?: Part
  readonly details?: readonly CommentDetails[]
  readonly marks: readonly Mark[]
  readonly gone: ReadonlySet<string>
}
const told = (list: readonly Comment[]): string =>
  JSON.stringify(list.toSorted((a, b) => (a.id < b.id ? -1 : 1)).map(({ at: _at, from: _from, ...rest }) => rest))

export function writeComments(doc: DocReader, comments: readonly Comment[]): WrittenComments {
  const places = placesOfComments(doc),
    before = commentsIn(doc, places)
  const numbers = new Set(
    before.flatMap((c) => [c.id, ...c.replies.map((r) => r.id)]).flatMap((id) => numberOfComment(id) ?? []),
  )
  const kept = comments.filter((c) => doc.addressOf(c.at) !== undefined)
  if (told(before) === told(kept)) return { kind: 'same', marks: [], gone: new Set() }
  const known = new Map(numberedComments(treeOfRelated(doc, 'comments')).map((e) => [e.attributes['w:id'] ?? '', e])),
    marks: Mark[] = [],
    elements: Element[] = [],
    about: Element[] = [],
    used = new Set<string>()
  let last = [...numbers].reduce((most, n) => Math.max(most, Number(n)), -1)
  for (const comment of kept) {
    const own = numberOfComment(comment.id),
      first = own !== undefined && numbers.has(own) ? own : undefined
    let parent: string | undefined
    for (const said of [comment, ...comment.replies]) {
      const had = numberOfComment(said.id),
        number = had !== undefined && numbers.has(had) ? had : String(++last),
        old = known.get(number),
        paragraph = paragraphNumber(`${comment.id}/${said.id}`)
      used.add(number)
      const same =
        old !== undefined && textOfComment(old) === said.text
          ? withLastNumber(old, paragraph)
          : element(
              'w:comment',
              {
                'w:id': number,
                'w:author': said.byName,
                ...(said.when === '' ? {} : { 'w:date': said.when }),
                'w:initials': initials(said.byName),
              },
              linesOf(said.text, paragraph),
            )
      const id = childrenOf(same, 'w:p').at(-1)?.attributes['w14:paraId'] ?? paragraph
      elements.push(same)
      about.push(
        element('w15:commentEx', {
          'w15:paraId': id,
          'w15:paraIdParent': parent,
          'w15:done': comment.open ? '0' : '1',
        }),
      )
      parent ??= id
      if (places.has(number)) continue
      const range =
        rangeOf(doc, comment.at) ??
        (first === undefined || places.get(first) === undefined ? undefined : rangeOf(doc, places.get(first) ?? ''))
      if (range !== undefined)
        marks.push({
          range,
          start: [element('w:commentRangeStart', { 'w:id': number })],
          end: [
            element('w:commentRangeEnd', { 'w:id': number }),
            element('w:r', {}, [element('w:commentReference', { 'w:id': number })]),
          ],
        })
    }
  }
  const gone = new Set([...numbers].filter((n) => !used.has(n)))
  if (elements.length === 0) return { kind: 'none', marks, gone }
  const own = doc.related('comments')
  const part = (type: string, root: Element): Part => ({
    type,
    relations: own === undefined ? [] : (doc.part(own)?.relations ?? []),
    content: { kind: 'bytes', bytes: bytesOfText(writeXml(root)) },
  })
  return {
    kind: 'new',
    marks,
    gone,
    comments: part(
      contentTypes.comments,
      withNamespaces(
        withChildren(
          treeOfRelated(doc, 'comments') ??
            element('w:comments', { ...declared('w', 'r', 'mc', 'w14', 'w15'), 'mc:Ignorable': 'w14 w15' }),
          elements,
        ),
      ),
    ),
    extended: {
      ...part(
        contentTypes.commentsExtended,
        element('w15:commentsEx', { ...declared('mc', 'w15'), 'mc:Ignorable': 'w15' }, about),
      ),
      relations: [],
    },
    details: detailsOf(doc, new Set(about.map((e) => e.attributes['w15:paraId'] ?? ''))),
  }
}
function detailsOf(doc: DocReader, paragraphs: ReadonlySet<string>): readonly CommentDetails[] {
  const [ids, extensible] = [treeOfRelated(doc, 'commentsIds'), treeOfRelated(doc, 'commentsExtensible')],
    identities = childrenOf(ids, 'w16cid:commentId').filter((e) => paragraphs.has(e.attributes['w16cid:paraId'] ?? '')),
    durable = new Set(identities.map((e) => e.attributes['w16cid:durableId'] ?? ''))
  const kept = (
    kind: CommentDetails['kind'],
    root: Element | undefined,
    rows: readonly Element[],
  ): readonly CommentDetails[] => {
    const path = doc.related(kind),
      part = path === undefined ? undefined : doc.part(path)
    return root === undefined || path === undefined || part === undefined || rows.length === 0
      ? []
      : [
          {
            kind,
            path,
            part: { ...part, content: { kind: 'bytes', bytes: bytesOfText(writeXml(withChildren(root, rows))) } },
          },
        ]
  }
  return [
    ...kept('commentsIds', ids, identities),
    ...kept(
      'commentsExtensible',
      extensible,
      childrenOf(extensible, 'w16cex:commentExtensible').filter((e) =>
        durable.has(e.attributes['w16cex:durableId'] ?? ''),
      ),
    ),
  ]
}
const paragraphNumber = (text: string): string =>
  ((hashOf(text) % 0x7ffffffe) + 1).toString(16).toUpperCase().padStart(8, '0')
const initials = (name: string): string =>
  name
    .split(/\s+/)
    .map((w) => w.slice(0, 1))
    .join('')
    .slice(0, 9)
function withLastNumber(comment: Element, number: string): Element {
  const paragraphs = childrenOf(comment, 'w:p'),
    last = paragraphs.at(-1)
  if (last === undefined) return withChildren(comment, [element('w:p', { 'w14:paraId': number })])
  return last.attributes['w14:paraId'] !== undefined
    ? comment
    : withChildren(
        comment,
        comment.children.map((c) => (c === last ? withAttributes(last, { 'w14:paraId': number }) : c)),
      )
}
const linesOf = (text: string, number: string): readonly Element[] =>
  text
    .split('\n')
    .map((line, i, all) =>
      element('w:p', i === all.length - 1 ? { 'w14:paraId': number } : {}, [
        element('w:r', {}, line === '' ? [] : [textNode(line)]),
      ]),
    )
export const withoutComments = (e: Element, gone: ReadonlySet<string> | 'all'): Element => {
  const children = e.children.flatMap((c): readonly Node[] => {
    if (typeof c === 'string') return [c]
    if (
      /^w:comment(RangeStart|RangeEnd|Reference)$/.test(c.name) &&
      (gone === 'all' || gone.has(c.attributes['w:id'] ?? ''))
    )
      return []
    const next = withoutComments(c, gone)
    return next !== c && c.name === 'w:r' && next.children.every((x) => typeof x !== 'string' && x.name === 'w:rPr')
      ? []
      : [next]
  })
  return children.length === e.children.length && children.every((c, i) => c === e.children[i])
    ? e
    : withChildren(e, children)
}
export const commentKinds: readonly (keyof typeof relationTypes)[] = [
  'comments',
  'commentsExtended',
  'commentsIds',
  'commentsExtensible',
]
