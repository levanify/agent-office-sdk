import { Schema } from 'effect'
import { KeptXml, type ArtifactId } from '@office/core'
import {
  bytesOfText,
  canonicalXml,
  isElement,
  readXml,
  textOfBytes,
  withChildren,
  writeXml,
  type Element,
} from '@office/ooxml'
import { withDeclaredNames, withoutOwn } from './names.ts'
import { changeReferences, idsUsed, readReference, referenceTo, type PartRelation } from './relations.ts'

export type PartContent =
  | { readonly kind: 'bytes'; readonly bytes: Uint8Array }
  | { readonly kind: 'tree'; readonly tree: Element; readonly original: Uint8Array | undefined }
export interface Part {
  readonly type: string
  readonly relations: readonly PartRelation[]
  readonly content: PartContent
  readonly loose: boolean
  readonly relationsFile?: Uint8Array
  readonly from?: ArtifactId | undefined
}

export const keptXml = (tree: Element): KeptXml => Schema.decodeUnknownSync(KeptXml)(writeXml(tree, false))
export const readKept = (xml: KeptXml): Element => readXml(xml)

const gap = /^[ \t\r\n]*$/
function withoutGaps(e: Element): Element {
  if (!e.children.some(isElement)) return e
  return withChildren(
    e,
    e.children.filter((c) => isElement(c) || !gap.test(c)).map((c) => (isElement(c) ? withoutGaps(c) : c)),
  )
}
const namedTree = (bytes: Uint8Array): Element => withoutGaps(readXml(canonicalXml(textOfBytes(bytes))))
const withReferences = (tree: Element, relations: readonly PartRelation[]): Element => {
  if (relations.length === 0) return tree
  const known = new Map(relations.map((r) => [r.id, referenceTo(r.type, r.target, r.external)]))
  return changeReferences(tree, (value) => known.get(value) ?? value)
}
export const treeOf = (part: Part): Element =>
  part.content.kind === 'tree' ? part.content.tree : withReferences(namedTree(part.content.bytes), part.relations)

export const bytesPart = (
  type: string,
  bytes: Uint8Array,
  relations: readonly PartRelation[] = [],
  relationsFile?: Uint8Array,
): Part => ({
  type,
  relations,
  content: { kind: 'bytes', bytes },
  loose: false,
  ...(relationsFile === undefined ? {} : { relationsFile }),
})
export const isEmbedded = (part: Part): boolean =>
  part.content.kind === 'bytes' && !part.type.endsWith('xml') && !/^(image|audio|video)\//.test(part.type)
export const treePart = (type: string, tree: Element, relations: readonly PartRelation[] = []): Part => ({
  type,
  relations,
  content: { kind: 'tree', tree, original: undefined },
  loose: false,
})
export function withTree(part: Part, tree: Element): Part {
  if (part.content.kind === 'tree') return { ...part, content: { ...part.content, tree } }
  const used = idsUsed(namedTree(part.content.bytes))
  return {
    ...part,
    relations: part.relations.map((r) => ({ ...r, referenced: used.has(r.id) })),
    content: { kind: 'tree', tree, original: part.content.bytes },
  }
}

export function settledPart(part: Part, first: (tree: Element) => Element): Part {
  if (part.content.kind === 'bytes' || part.content.original === undefined) return part
  const asItWas: Part = {
    ...part,
    relations: part.relations.map((r) => ({ ...r, referenced: false })),
    content: { kind: 'bytes', bytes: part.content.original },
  }
  return writeXml(part.content.tree, false) === writeXml(first(treeOf(asItWas)), false) ? asItWas : part
}

export function withRenamedTargets(tree: Element, renamed: ReadonlyMap<string, string>): Element {
  return changeReferences(tree, (value) => {
    const r = readReference(value),
      to = r === undefined || r.external ? undefined : renamed.get(r.target)
    return r === undefined || to === undefined ? value : referenceTo(r.type, to)
  })
}
export function copyOfPart(part: Part, renamed: ReadonlyMap<string, string>): Part {
  const relations = part.relations.map((r) => ({
    ...r,
    target: r.external ? r.target : (renamed.get(r.target) ?? r.target),
  }))
  return {
    type: part.type,
    loose: false,
    relations,
    from: part.from,
    content:
      part.content.kind === 'bytes'
        ? part.content
        : { kind: 'tree', tree: withRenamedTargets(part.content.tree, renamed), original: undefined },
  }
}

export interface WrittenPart {
  readonly bytes: Uint8Array
  readonly relations: readonly PartRelation[]
}
export function writtenPart(part: Part): WrittenPart {
  if (part.content.kind === 'bytes') return { bytes: part.content.bytes, relations: part.relations }
  const { original, tree } = part.content
  const known = new Map(part.relations.map((r) => [referenceTo(r.type, r.target, r.external), r.id])),
    ids = new Set(part.relations.map((r) => r.id))
  const used = new Map<string, PartRelation>()
  const relations = part.relations.filter((r) => !r.referenced)
  let next = 1
  const numbered = changeReferences(tree, (value) => {
    const reference = readReference(value)
    if (reference === undefined) return value
    const before = known.get(value) ?? used.get(value)?.id
    let id = before
    if (id === undefined) {
      while (ids.has(`rId${next}`)) next++
      id = `rId${next}`
      ids.add(id)
    }
    if (!used.has(value)) used.set(value, { id, ...reference, referenced: true })
    return id
  })
  const text = writeXml(withDeclaredNames(withoutOwn(numbered)))
  if (
    original !== undefined &&
    writeXml(
      withoutOwn(
        changeReferences(withReferences(namedTree(original), part.relations), (value) => known.get(value) ?? value),
      ),
    ) === text
  )
    return { bytes: original, relations: part.relations }
  const byId = new Map([...relations, ...used.values()].map((r) => [r.id, r]))
  const inOrder = part.relations.flatMap((r) => {
    const kept = byId.get(r.id)
    byId.delete(r.id)
    return kept === undefined ? [] : [kept]
  })
  return { bytes: bytesOfText(text), relations: [...inOrder, ...byId.values()] }
}
