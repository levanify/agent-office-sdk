import { isRefusal, type Refusal } from '@office/core'
import { asTheyStand, type Source } from '@office/draw'
import { readSpot } from '../model/address.ts'
import type { DocReader } from '../model/doc.ts'
import { orderInDocument } from '../model/file-order.ts'
import { markOf } from '../model/ids.ts'
import { nearTo } from './reach.ts'
import { withoutSource } from './unsourced.ts'

export interface TraceStep { readonly place: string; readonly from: string; readonly value?: string; readonly link?: string }
function sourceInWords(doc: DocReader, s: Source): string {
  const words = readSpot(s.at), p = words === undefined ? undefined : doc.find(words.block), isOld = words?.words !== undefined && p?.name === 'w:p' && markOf(doc.inline(p).text) !== words.words.was
  return ['A source', s.web, s.upload, s.page === undefined ? undefined : `page ${s.page}`, s.quote === undefined ? undefined : `"${s.quote}"`, s.note, isOld ? 'given before the text of this paragraph was changed' : undefined].filter((x) => x !== undefined).join(', ')
}
export function traceOf(doc: DocReader, place: string | undefined): readonly TraceStep[] | Refusal<'invalid'> {
  const near = nearTo(doc, place)
  if (isRefusal(near)) return near
  const { links, sources } = doc.margin, steps = [
    ...links.map((l) => ({ at: l.at, from: 'Linked from another file', link: l.id, value: l.shown })),
    ...sources.map((s) => ({ at: s.at, from: sourceInWords(doc, s) })),
    ...withoutSource(doc).map(({ at, numbers }) => ({ at, from: 'Typed here or in the uploaded file, without a source', value: numbers.join(', ') })),
  ].filter((s) => near(s.at))
  return asTheyStand(steps, (s) => orderInDocument(doc, s.at)).map(({ at, ...step }) => ({ place: doc.addressOf(at) ?? at, ...step }))
}
