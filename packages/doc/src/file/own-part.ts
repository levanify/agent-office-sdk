import { readAs, UserText, listOf, record, refuse } from '@office/core'
import { Link, Source, type MarginReader } from '@office/draw'
import {
  bytesOfText,
  element,
  everyElement,
  readXml,
  textOf,
  textOfBytes,
  writeXml,
  type Element,
  type Node,
} from '@office/ooxml'
import { Result, Schema } from 'effect'
import type { Doc, DocReader } from '../model/doc.ts'
import { readLinked } from './linked-in-files.ts'
import { blockHolding, bookmark, rangeOf, type Mark } from '../model/marks.ts'
import { relationTypes, type Part } from '../model/parts.ts'
import { paragraphsIn } from '../model/flow.ts'
import { readBlockId, type BlockId } from '../model/ids.ts'
import { idOf, withoutIds } from '../model/tree.ts'
import { isThrough } from '../model/story.ts'

export const ownNamespace = 'urn:agent-office-sdk:document'
const Held = record({
  version: Schema.Literal(1),
  links: listOf(Link),
  sources: listOf(Source),
  marks: listOf(record({ name: Schema.String, element: Schema.String, rest: Schema.String, anchor: Schema.String })),
})
type Held = typeof Held.Type
export const markName = (n: number): string => `_office_${n}`
const isOwn = (bytes: Uint8Array): boolean =>
  bytes.length < 50_000_000 && textOfBytes(bytes.slice(0, 600)).includes(ownNamespace)
export const ownPath = (doc: DocReader): string | undefined =>
  doc.part(doc.main)?.relations.find((r) => {
    const part = r.external || r.type !== relationTypes.customXml ? undefined : doc.part(r.target)
    return part?.content.kind === 'bytes' && isOwn(part.content.bytes)
  })?.target

export function readOwnPart(doc: Doc): void {
  const path = ownPath(doc),
    content = path === undefined ? undefined : doc.part(path)?.content
  if (path === undefined || content?.kind !== 'bytes') {
    readLinked(doc, [])
    return
  }
  const read = readAs(Held, jsonIn(textOf(readXml(textOfBytes(content.bytes)))))
  forget(doc, path)
  if (Result.isFailure(read)) {
    readLinked(doc, [])
    return
  }
  const held = read.success,
    anchors = new Map<string, string>()
  for (const m of held.marks) {
    const block = blockHolding(doc, (e) => e.name === 'w:bookmarkStart' && e.attributes['w:name'] === m.name),
      wanted = block === undefined ? undefined : around(doc, block, m.element)
    if (wanted !== undefined) anchors.set(m.anchor, wanted + m.rest)
  }
  const moved = (at: UserText): UserText => UserText.make(anchors.get(at) ?? at)
  for (const link of held.links) {
    if (anchors.has(link.at)) doc.margin.putLink(link.id, { ...link, at: moved(link.at) })
  }
  readLinked(doc, held.links)
  for (const source of held.sources)
    if (anchors.has(source.at)) doc.margin.putSource(source.id, { ...source, at: moved(source.at) })
  dropOwnMarks(
    doc,
    held.marks.map((m) => m.name),
  )
}
const jsonIn = (text: string): unknown => {
  const read = Schema.decodeUnknownResult(Schema.fromJsonString(Schema.Unknown))(text)
  return Result.isSuccess(read) ? read.success : refuse('invalid', 'This is not JSON')
}
function around(doc: DocReader, block: BlockId, name: string): BlockId | undefined {
  const above = doc.storyOf(block)?.pathTo(block) ?? []
  const found = above.findLast((e) => e.name === name)
  return found === undefined ? block : idOf(found)
}
function forget(doc: Doc, path: string): void {
  const relation = doc.part(doc.main)?.relations.find((r) => r.target === path)
  if (relation !== undefined) doc.relate(doc.main, relation.id, undefined)
  for (const r of doc.part(path)?.relations ?? []) doc.putPart(r.target, undefined)
  doc.putPart(path, undefined)
}
function dropOwnMarks(doc: Doc, names: readonly string[]): void {
  const numbers = new Set<string>(),
    wanted = new Set(names)
  const without = (e: Element): Element => {
    const children = e.children.flatMap((c): readonly Node[] => {
      if (typeof c === 'string') return [c]
      if (c.name === 'w:bookmarkStart' && wanted.has(c.attributes['w:name'] ?? '')) {
        numbers.add(c.attributes['w:id'] ?? '')
        return []
      }
      return c.name === 'w:bookmarkEnd' && numbers.has(c.attributes['w:id'] ?? '')
        ? []
        : [isThrough(c.name) || c.name === 'w:p' ? without(c) : c]
    })
    return children.length === e.children.length && children.every((c, i) => c === e.children[i])
      ? e
      : { ...e, children }
  }
  if (names.length > 0)
    for (const story of doc.stories)
      for (const b of story.blocks) {
        const id = idOf(b)
        if (
          id !== undefined &&
          [...paragraphsIn([b])].some((p) =>
            [...everyElement(p)].some(
              (e) =>
                wanted.has(e.attributes['w:name'] ?? '') ||
                (e.name === 'w:bookmarkEnd' && numbers.has(e.attributes['w:id'] ?? '')),
            ),
          )
        )
          doc.change(id, without)
      }
}

export interface OwnPart {
  readonly part: Part
  readonly properties: Part
  readonly marks: readonly Mark[]
}
export function writeOwnPart(doc: DocReader, margin: MarginReader): OwnPart | undefined {
  const kept = {
    links: margin.links.filter((l) => doc.addressOf(l.at) !== undefined),
    sources: margin.sources.filter((s) => doc.addressOf(s.at) !== undefined),
  }
  if (kept.links.length === 0 && kept.sources.length === 0) return undefined
  const marks: Mark[] = [],
    named: Held['marks'][number][] = [],
    inText = new Set(kept.links.filter((l) => l.at.endsWith(`/${l.id}`)).map((l) => l.at))
  for (const anchor of new Set([...kept.links.map((l) => l.at), ...kept.sources.map((s) => s.at)])) {
    const range = inText.has(anchor) ? undefined : rangeOf(doc, anchor),
      id = readBlockId(/^k_[0-9A-Za-z]+/.exec(anchor)?.[0]),
      e = id === undefined ? undefined : doc.find(id)
    if (range === undefined || id === undefined || e === undefined) continue
    const name = markName(named.length + 1),
      own = bookmark(`office${named.length + 1}`, name)
    marks.push({ range, start: [own.start], end: [own.end] })
    named.push({ name, element: e.name, rest: anchor.slice(id.length), anchor })
  }
  const held: Held = { version: 1, ...kept, marks: named },
    xml = element('office', { xmlns: ownNamespace }, [JSON.stringify(held)])
  const store = element(
    'ds:datastoreItem',
    {
      'ds:itemID': '{6F0B3C52-7C1E-4D5B-9A52-0FF1CE5D0C01}',
      'xmlns:ds': 'http://schemas.openxmlformats.org/officeDocument/2006/customXml',
    },
    [element('ds:schemaRefs', {}, [element('ds:schemaRef', { 'ds:uri': ownNamespace })])],
  )
  return {
    marks,
    part: {
      type: 'application/xml',
      relations: [],
      content: { kind: 'bytes', bytes: bytesOfText(writeXml(withoutIds(xml))) },
    },
    properties: {
      type: 'application/vnd.openxmlformats-officedocument.customXmlProperties+xml',
      relations: [],
      content: { kind: 'bytes', bytes: bytesOfText(writeXml(store)) },
    },
  }
}
