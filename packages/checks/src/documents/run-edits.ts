import { OpenArtifact, type Context, type RawEdit, Recorded } from '@office/core'
import { changeFor, doc, readDocument, saveSnapshot, snapshotFor, writeDocument, type Doc, type DocReader } from '@office/doc'
import { writeXml } from '@office/ooxml'
import { settling } from './sample-document.ts'

export interface Ran { readonly after: Uint8Array; readonly recorded: Recorded; readonly wrong: string | undefined; readonly file: Uint8Array; readonly live: boolean }
const decoder = new TextDecoder()
const same = (a: Uint8Array, b: Uint8Array): boolean => a.length === b.length && a.every((x, i) => x === b[i])
function difference(a: Uint8Array, b: Uint8Array): string {
  const one = decoder.decode(a), two = decoder.decode(b)
  let i = 0
  while (i < one.length && one[i] === two[i]) i++
  return `${one.slice(Math.max(0, i - 200), i + 200)}\n  became\n${two.slice(Math.max(0, i - 200), i + 200)}`
}
const seen = (d: DocReader): string => [d.title, ...d.paths.toSorted().flatMap((p) => { const tree = d.tree(p); return tree === undefined ? [] : [`${p}\n${writeXml(tree, false)}`] }), JSON.stringify(d.margin.comments), JSON.stringify(d.margin.links), JSON.stringify(d.margin.sources)].join('\n')
function viewerDiffers(start: Uint8Array, after: Uint8Array, recorded: Recorded, role: 'viewer' | 'commenter'): string | undefined {
  const viewer = new OpenArtifact<DocReader, Doc>(doc, snapshotFor(doc.open(start), role)), told = changeFor(recorded, role, doc.open(after))
  if (told === 'open it again') return undefined
  viewer.replay(told)
  const mine = seen(viewer.reader), right = seen(doc.open(snapshotFor(doc.open(after), role)))
  return mine === right ? undefined : difference(new TextEncoder().encode(right), new TextEncoder().encode(mine))
}
export type Finished = { readonly refused: string } | Ran
export function runEdits(start: Uint8Array, edits: readonly RawEdit[], context: Context): Finished {
  const file = new OpenArtifact<DocReader, Doc>(doc, start), before = file.save(), recorded = file.request(edits, context, settling)
  if ('refusal' in recorded) return { refused: same(file.save(), before) ? recorded.refusal.message : `A refused edit changed the file: ${difference(before, file.save())}` }
  const after = file.save(), written = writeDocument(file.reader, { copy: 'full' }).bytes, finish = (wrong: string | undefined): Ran => ({ after, recorded, wrong, file: written, live: changeFor(recorded, 'viewer', doc.open(after)) !== 'open it again' })
  if (!same(saveSnapshot(doc.open(after)), after)) return finish(`Saved and opened again, it is different: ${difference(after, saveSnapshot(doc.open(after)))}`)
  file.takeBack(recorded)
  if (!same(file.save(), before)) return finish(`Undo gave something else: ${difference(before, file.save())}`)
  file.replay(recorded)
  if (!same(file.save(), after)) return finish(`Redo gave something else: ${difference(after, file.save())}`)
  const copy = new OpenArtifact<DocReader, Doc>(doc, start)
  copy.replay(Recorded.parse(JSON.parse(JSON.stringify(recorded))))
  if (!same(copy.save(), after)) return finish(`On another copy it gave something else: ${difference(after, copy.save())}`)
  for (const role of ['viewer', 'commenter'] as const) { const other = viewerDiffers(start, after, recorded, role); if (other !== undefined) return finish(`A ${role} who follows along sees something else: ${other}`) }
  const { doc: again, notes } = readDocument(written, file.reader.title)
  if (notes.some((n) => !n.includes('tracked changes'))) return finish(`Our own file opens with notes: ${notes.join('. ')}`)
  const texts = (d: DocReader): string => d.blocks.map((b) => (b.kind === 'paragraph' ? d.inline(b.element).text : b.kind)).join('\n')
  return finish(texts(again) === texts(file.reader) ? undefined : `Written and read, the text is different:\n${texts(file.reader)}\n  became\n${texts(again)}`)
}
