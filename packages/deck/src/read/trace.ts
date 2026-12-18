import { isRefusal, type Refusal } from '@office/core'
import type { Link, Source } from '@office/draw'
import { anchorOf } from '../model/address.ts'
import type { DeckReader } from '../model/deck.ts'
import { found } from './places.ts'
import { withoutSource } from './unsourced.ts'

export interface TraceStep { readonly place: string; readonly from: string; readonly value?: string; readonly link?: string }
const changed: ReadonlyMap<Link['state'], string> = new Map([['changed', '. The other file has changed since'], ['gone', '. It is not in the other file any more'], ['not_checked_yet', '. Not checked yet']])
const ofLink = (place: string, link: Link): TraceStep => ({ place, from: `Linked from another file${changed.get(link.state) ?? ''}`, link: link.id, ...(link.shown === '' ? {} : { value: link.shown }) })
const ofSource = (place: string, s: Source): TraceStep => ({ place, from: ['A source', s.web, s.upload, s.page === undefined ? undefined : `page ${s.page}`, s.quote === undefined ? undefined : `"${s.quote}"`, s.note].filter((x) => x !== undefined).join(', ') })

export function traceOf(deck: DeckReader, place: string | undefined): readonly TraceStep[] | Refusal<'invalid'> {
  const at = place === undefined ? undefined : found(deck, place)
  if (isRefusal(at)) return at
  const open = withoutSource(deck, at === undefined ? undefined : [at.slide]), step = ({ at: anchor, numbers }: (typeof open)[number]): TraceStep => ({ place: deck.addressOf(anchor) ?? anchor, from: 'Typed here or in the uploaded file, without a source', value: numbers.join(', ') })
  if (at === undefined) return open.map(step)
  const here = anchorOf(at), near = (anchor: string): boolean => anchor === here || anchor.startsWith(`${here}/`) || here.startsWith(`${anchor}/`), { links, sources } = deck.margin
  return [
    ...links.filter((l) => near(l.at)).map((l) => ofLink(deck.addressOf(l.at) ?? '', l)), ...sources.filter((s) => near(s.at)).map((s) => ofSource(deck.addressOf(s.at) ?? '', s)),
    ...open.filter((o) => near(o.at)).map(step),
  ]
}
