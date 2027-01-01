import { Schema } from 'effect'
import { taking, isRefusal, type Context, type Refusal, type UserText } from '@office/core'
import { LinkedNumber } from '@office/draw'
import type { Element } from '@office/ooxml'
import type { DeckChange } from './changes.ts'
import { numberShown, type NumberShown } from './linked-number.ts'
import { TextStyleInput, withTextStyle } from './style-input.ts'
import { changeRuns, plainText, putInside, type Stretch } from './text-body.ts'

const text = Schema.String.check(Schema.isMaxLength(200_000)),
  inPlaceOfANumber = '\ufffc'
export const Words = Schema.Union([
  text.annotate({ description: 'A new line begins a paragraph' }),
  Schema.Array(
    Schema.Union([
      taking({ text, style: Schema.optional(TextStyleInput) }),
      taking({ linked: LinkedNumber, style: Schema.optional(TextStyleInput) }),
    ]),
  ).check(Schema.isMinLength(1), Schema.isMaxLength(2_000)),
]).annotate({
  description:
    'Text or runs like {"text":"Revenue of "}, {"linked":{"artifact":"a_1","address":"Model!C12"}}. Links track sheet numbers.',
})
export type Words = typeof Words.Type

export interface SaidWords {
  readonly text: string
  readonly finished: (body: Element, from: number) => Element
  readonly linked: readonly DeckChange[]
}
interface Piece {
  readonly at: Stretch
  readonly style: TextStyleInput | undefined
  readonly number: NumberShown | undefined
}
export function saidWords(words: Words, home: UserText, context: Context): SaidWords | Refusal<'invalid'> {
  if (typeof words === 'string') return { text: plainText(words), finished: (body) => body, linked: [] }
  const pieces: Piece[] = []
  let all = ''
  for (const said of words) {
    const number = 'linked' in said ? numberShown(context, home, said.linked) : undefined,
      from = all.length
    if (isRefusal(number)) return number
    all += 'text' in said ? plainText(said.text) : inPlaceOfANumber
    pieces.push({ at: { from, to: all.length }, style: said.style, number })
  }
  const finished = (body: Element, start: number): Element =>
    pieces.reduceRight((now, { at, style, number }) => {
      const here = { from: start + at.from, to: start + at.to },
        styled =
          style === undefined || here.from === here.to ? now : changeRuns(now, here, (s) => withTextStyle(s, style))
      return number === undefined ? styled : (putInside(styled, here, number.field) ?? styled)
    }, body)
  return { text: all, finished, linked: pieces.flatMap((p) => (p.number === undefined ? [] : [p.number.change])) }
}
