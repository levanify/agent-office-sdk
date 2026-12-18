import type { Role } from '@office/core'
import { openSnapshot, read, searchEntries, snapshotFor, writeDocument, type DocReader } from '@office/doc'
import { writeXml } from '@office/ooxml'
import { everyTextIn } from '../access/added-parts.ts'

const ranks: Readonly<Record<string, number>> = { viewer: 1, commenter: 2, editor: 3, owner: 4 }
const decoder = new TextDecoder()
export function partsOf(d: DocReader): string {
  return d.paths.map((path) => {
    const tree = d.tree(path), part = d.part(path)
    return [path, part?.type, tree === undefined ? part?.content.kind === 'bytes' ? decoder.decode(part.content.bytes) : '' : writeXml(tree, false), JSON.stringify(part?.relations ?? [])].join('\n')
  }).join('\n')
}
export function everythingReached(doc: DocReader, role: Role): string {
  const snapshot = snapshotFor(doc, role), shown = openSnapshot(snapshot)
  return JSON.stringify([
    decoder.decode(snapshot), partsOf(shown), shown.title, shown.margin.links, shown.margin.sources, shown.margin.comments,
    ...(['outline', 'content', 'comments', 'trace'] as const).map((what) => read(doc, { what, place: undefined, after: undefined, limit: 10_000, role })),
    ...(role === 'editor' || role === 'owner' ? [] : shown.blocks.map((b) => read(doc, { what: 'trace', place: b.id, after: undefined, limit: 10_000, role }))),
    searchEntries(doc).filter((e) => (ranks[e.role] ?? 9) <= (ranks[role] ?? 0)), everyTextIn(writeDocument(doc, { copy: 'clean' }).bytes),
  ])
}
