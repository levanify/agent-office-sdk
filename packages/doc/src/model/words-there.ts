import { Schema } from 'effect'
import { Amount, UserText } from '@office/core'
import type { WordsThere } from '@office/draw'
import { elementsOf } from '@office/ooxml'
import { readSpot, writeSpot } from './address.ts'
import type { DocReader } from './doc.ts'
import { markOf, textOffset, type BlockId } from './ids.ts'
import { holderOf } from './places.ts'

const startsOf = (text: string, words: string): readonly number[] => {
  const out: number[] = []
  for (let at = text.indexOf(words); at >= 0; at = text.indexOf(words, at + 1)) out.push(at)
  return out
}
export function wordsAt(doc: DocReader, anchor: string): WordsThere | undefined {
  const spot = readSpot(anchor),
    p =
      spot === undefined || spot.inside !== undefined || spot.drawing !== undefined ? undefined : doc.find(spot.block),
    text = p?.name === 'w:p' ? doc.inline(p).text : undefined
  if (spot !== undefined && spot.words === undefined)
    return text === undefined || text === ''
      ? undefined
      : {
          text: Schema.decodeUnknownSync(UserText)(text),
          nth: Schema.decodeUnknownSync(Amount)(0),
          of: Schema.decodeUnknownSync(Amount)(1),
        }
  if (
    spot?.words === undefined ||
    text === undefined ||
    markOf(text) !== spot.words.was ||
    spot.words.to <= spot.words.from
  )
    return undefined
  const said = text.slice(spot.words.from, spot.words.to),
    starts = startsOf(text, said)
  return {
    text: Schema.decodeUnknownSync(UserText)(said),
    nth: Schema.decodeUnknownSync(Amount)(starts.indexOf(spot.words.from)),
    of: Schema.decodeUnknownSync(Amount)(starts.length),
  }
}
const stoodBefore = (doc: DocReader, block: BlockId, words: string): boolean => {
  const p = doc.find(block)
  if (p?.name !== 'w:p' || doc.inline(p).text.includes(words)) return false
  const holder = holderOf(doc, block),
    beside = elementsOf(doc.find(holder) ?? doc.storyOf(block)?.container ?? p)
  return beside
    .slice(beside.indexOf(p) + 1)
    .some((next) => next.name === 'w:p' && doc.inline(next).text.endsWith(words))
}
export function anchorNow(doc: DocReader, anchor: UserText, words: WordsThere | undefined): UserText | undefined {
  const spot = readSpot(anchor),
    p = spot === undefined ? undefined : doc.find(spot.block)
  if (spot !== undefined && spot.words === undefined)
    return words !== undefined && stoodBefore(doc, spot.block, words.text) ? undefined : anchor
  if (spot?.words === undefined || p?.name !== 'w:p') return anchor
  const { text } = doc.inline(p)
  if (markOf(text) === spot.words.was) return anchor
  const starts = words === undefined ? [] : startsOf(text, words.text),
    from = words === undefined || starts.length !== words.of ? undefined : starts[words.nth]
  return words === undefined || from === undefined
    ? undefined
    : writeSpot({
        block: spot.block,
        words: { from: textOffset(from), to: textOffset(from + words.text.length), was: markOf(text) },
      })
}
