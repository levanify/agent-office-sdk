import { isRefusal, type Refusal } from '@office/core'
import type { Link, Source } from '@office/draw'
import { readSpot } from '../model/address.ts'
import type { DocReader } from '../model/doc.ts'
import { paragraphsIn } from '../model/flow.ts'
import { markOf } from '../model/ids.ts'
import { idOf } from '../model/tree.ts'
import { reachOf, type Reach } from './reach.ts'
import { withoutSource, type Numbered } from './unsourced.ts'

export interface TraceStep { readonly place: string; readonly from: string; readonly value?: string; readonly link?: string }
const changed: ReadonlyMap<Link['state'], string> = new Map([['changed', '. The other file has changed since'], ['gone', '. It is not in the other file any more'], ['not_checked_yet', '. Not checked yet']])
const ofLink = (place: string, link: Link): TraceStep => ({ place, from: `Linked from another file${changed.get(link.state) ?? ''}`, link: link.id, ...(link.shown === '' ? {} : { value: link.shown }) })
function ofSource(doc: DocReader, place: string, s: Source): TraceStep {
  const words = readSpot(s.at), p = words === undefined ? undefined : doc.find(words.block), isOld = words?.words !== undefined && p?.name === 'w:p' && markOf(doc.inline(p).text) !== words.words.was
  return { place, from: ['A source', s.web, s.upload, s.page === undefined ? undefined : `page ${s.page}`, s.quote === undefined ? undefined : `"${s.quote}"`, s.note, isOld ? 'given before the text of this paragraph was changed' : undefined].filter((x) => x !== undefined).join(', ') }
}
export function traceOf(doc: DocReader, place: string | undefined): Iterable<TraceStep> | Refusal<'invalid'> {
  const at = place === undefined ? undefined : reachOf(doc, place)
  return isRefusal(at) ? at : stepsIn(doc, at)
}
function* stepsIn(doc: DocReader, at: Reach | undefined): Generator<TraceStep> {
  const step = ({ at: anchor, numbers }: Numbered): TraceStep => ({ place: doc.addressOf(anchor) ?? anchor, from: 'Typed here or in the uploaded file, without a source', value: numbers.join(', ') })
  if (at === undefined) { for (const n of withoutSource(doc)) yield step(n); return }
  const tops = at.kind === 'blocks' ? at.blocks.map((b) => b.element) : [at.element], inside = new Set<string | undefined>([at.id, ...doc.placeOf(at.id).split('/'), ...tops.flatMap((e) => [idOf(e), ...[...paragraphsIn(e.name === 'w:p' || e.name === 'w:tbl' ? [e] : e.children.filter((c) => typeof c !== 'string'))].map(idOf)])])
  const near = (anchor: string): boolean => inside.has(readSpot(anchor)?.block), { links, sources } = doc.margin
  for (const l of links) if (near(l.at)) yield ofLink(doc.addressOf(l.at) ?? '', l)
  for (const s of sources) if (near(s.at)) yield ofSource(doc, doc.addressOf(s.at) ?? '', s)
  for (const n of withoutSource(doc)) if (near(n.at)) yield step(n)
}
