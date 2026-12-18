import { Margin, StoredMargin } from '@office/draw'
import { bytesOfText, packFiles, readXml, textOfBytes, unpackFiles, writeXml, type PackedFile } from '@office/ooxml'
import { z } from 'zod'
import { Doc, type DocReader } from '../model/doc.ts'
import { PartPath } from '../model/ids.ts'
import type { Part } from '../model/parts.ts'

const StoredPart = z.object({ path: z.string(), type: z.string(), form: z.enum(['tree', 'bytes']), relations: z.array(z.object({ id: z.string(), type: z.string(), target: z.string(), external: z.boolean() })).readonly() })
const Snapshot = z.object({ version: z.literal(1), title: z.string(), savedTitle: z.string(), main: PartPath, parts: z.array(StoredPart).readonly(), margin: StoredMargin })
const packedAlready = /^image\/(png|jpeg|gif)|^video\/|^audio\/|\.(sheet|document|presentation)$/
const byName = (a: { readonly id: string }, b: { readonly id: string }): number => (a.id < b.id ? -1 : a.id > b.id ? 1 : 0)

export function saveSnapshot(doc: DocReader): Uint8Array {
  const files: PackedFile[] = [], parts: z.input<typeof StoredPart>[] = []
  for (const path of [...doc.paths].sort()) {
    const part = doc.part(path), tree = doc.tree(path)
    if (part === undefined) continue
    const squeeze = !packedAlready.test(part.type), name = String(parts.length), original = doc.original(path)
    parts.push({ path, type: part.type, form: part.content.kind, relations: [...part.relations].sort(byName) })
    files.push({ path: `now/${name}`, bytes: part.content.kind === 'bytes' ? part.content.bytes : bytesOfText(writeXml(tree ?? part.content.tree, false)), squeeze })
    if (original !== undefined) files.push({ path: `first/${name}`, bytes: original, squeeze })
  }
  const state: z.input<typeof Snapshot> = { version: 1, title: doc.title, savedTitle: doc.savedTitle, main: doc.main, parts, margin: StoredMargin.parse({ comments: doc.margin.comments, links: doc.margin.links, sources: doc.margin.sources }) }
  return packFiles([{ path: 'document.json', bytes: bytesOfText(JSON.stringify(state)), squeeze: true }, ...files])
}
export function openSnapshot(bytes: Uint8Array): Doc {
  const files = unpackFiles(bytes), state = Snapshot.parse(JSON.parse(textOfBytes(files.get('document.json') ?? new Uint8Array()))), originals = new Map<string, Uint8Array>()
  const parts = new Map(state.parts.map((stored, i): readonly [string, Part] => {
    const now = files.get(`now/${i}`) ?? new Uint8Array(), first = files.get(`first/${i}`)
    if (first !== undefined) originals.set(stored.path, first)
    return [stored.path, { type: stored.type, relations: stored.relations, content: stored.form === 'bytes' ? { kind: 'bytes', bytes: now } : { kind: 'tree', tree: readXml(textOfBytes(now)) } }]
  }))
  return new Doc({ title: state.title, savedTitle: state.savedTitle, main: state.main, parts, originals, margin: new Margin(state.margin) })
}
