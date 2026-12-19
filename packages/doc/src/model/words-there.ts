import { Amount, UserText } from '@office/core'
import type { WordsThere } from '@office/draw'
import { readSpot, writeSpot } from './address.ts'
import type { DocReader } from './doc.ts'
import { markOf, textOffset } from './ids.ts'

const startsOf = (text: string, words: string): readonly number[] => { const out: number[] = []; for (let at = text.indexOf(words); at >= 0; at = text.indexOf(words, at + 1)) out.push(at); return out }
export function wordsAt(doc: DocReader, anchor: string): WordsThere | undefined {
  const spot = readSpot(anchor), p = spot?.words === undefined ? undefined : doc.find(spot.block), text = p?.name === 'w:p' ? doc.inline(p).text : undefined
  if (spot?.words === undefined || text === undefined || markOf(text) !== spot.words.was || spot.words.to <= spot.words.from) return undefined
  const said = text.slice(spot.words.from, spot.words.to), starts = startsOf(text, said)
  return { text: UserText.parse(said), nth: Amount.parse(starts.indexOf(spot.words.from)), of: Amount.parse(starts.length) }
}
export function anchorNow(doc: DocReader, anchor: UserText, words: WordsThere | undefined): UserText | undefined {
  const spot = readSpot(anchor), p = spot?.words === undefined ? undefined : doc.find(spot.block)
  if (spot?.words === undefined || p?.name !== 'w:p') return anchor
  const { text } = doc.inline(p)
  if (markOf(text) === spot.words.was) return anchor
  const starts = words === undefined ? [] : startsOf(text, words.text), from = words === undefined || starts.length !== words.of ? undefined : starts[words.nth]
  return words === undefined || from === undefined ? undefined : writeSpot({ block: spot.block, words: { from: textOffset(from), to: textOffset(from + words.text.length), was: markOf(text) } })
}
