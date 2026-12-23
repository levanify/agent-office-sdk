import { isRefusal, namesInShort, type Refusal } from '@office/core'
import {
  asTheyStand,
  fromLink,
  fromNowhere,
  isAskedFor,
  sourceInWords,
  type Source,
  type SourceKind,
  type TraceStep,
} from '@office/draw'
import { addressOf, readSpot, textOfBlock } from '../model/address.ts'
import type { DocReader } from '../model/doc.ts'
import { orderInDocument } from '../model/file-order.ts'
import { markOf } from '../model/ids.ts'
import { nearTo } from './reach.ts'
import { numbersIn, withoutSource } from './unsourced.ts'

function cited(doc: DocReader, s: Source): { readonly from: string; readonly value: string } {
  const spot = readSpot(s.at),
    words = spot?.words,
    home = spot === undefined ? undefined : doc.find(spot.block),
    text = home === undefined || spot?.drawing !== undefined ? '' : textOfBlock(doc, home),
    isOld = words !== undefined && home?.name === 'w:p' && markOf(doc.inline(home).text) !== words.was
  return {
    from: `${sourceInWords(s)}${isOld ? ', given before the text of this paragraph was changed' : ''}`,
    value:
      words === undefined || isOld
        ? namesInShort(numbersIn(text).map((n) => n.text))
        : text.slice(words.from, words.to),
  }
}
export function traceOf(
  doc: DocReader,
  place: string | undefined,
  only: SourceKind | undefined,
  original = false,
): readonly TraceStep[] | Refusal<'invalid'> {
  const near = nearTo(doc, place)
  if (isRefusal(near)) return near
  const { links, sources } = doc.margin,
    steps = [
      ...links.map((l) => ({ at: l.at, from: fromLink, kind: 'linked' as const, link: l.id, value: l.shown })),
      ...sources.map((s) => ({ at: s.at, kind: 'cited' as const, ...cited(doc, s) })),
      ...withoutSource(doc).map(({ at, numbers }) => ({
        at,
        from: fromNowhere,
        kind: 'no_source' as const,
        value: numbers.join(', '),
      })),
    ]
      .filter(isAskedFor(only))
      .filter((s) => near(s.at) && doc.addressOf(s.at) !== undefined)
  return asTheyStand(steps, (s) => orderInDocument(doc, s.at)).map(({ at, value, ...step }) => ({
    ...(step.kind === 'no_source' ? { at } : {}),
    place: addressOf(doc, at, original) ?? at,
    ...step,
    ...(value === '' ? {} : { value }),
  }))
}
