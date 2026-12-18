import { z } from 'zod'
import { refuse, type Refusal } from '@office/core'
import { isInsideSign, signAround } from '@office/draw'
import type { Element } from '@office/ooxml'
import { markStretch } from './link-fields.ts'
import { bodyText, paragraphsOf, paragraphText, type Stretch } from './text-body.ts'

export const TextPart = z.union([
  z.strictObject({ find: z.string().min(1).max(10_000), which: z.int().min(1).optional() }).describe('The words themselves, and which time they appear if it is more than once'),
  z.strictObject({ from: z.int().min(0), to: z.int().min(0) }).describe('Letters counted from 0. A new paragraph counts as one'),
  z.strictObject({ paragraphs: z.array(z.int().min(1)).min(1).max(1_000) }).describe('Paragraphs counted from 1, next to each other'),
])
export type TextPart = z.infer<typeof TextPart>

export function stretchOf(body: Element, part: TextPart | undefined, mark?: string): Stretch | Refusal<'invalid'> {
  const text = bodyText(body)
  if (part === undefined) return mark === undefined ? { from: 0, to: text.length } : markStretch(body, mark) ?? refuse('invalid', 'That linked number is not in the text any more')
  if ('find' in part) {
    const starts: number[] = []
    for (let at = text.indexOf(part.find); at >= 0; at = text.indexOf(part.find, at + part.find.length)) if (!isInsideSign(text, at) && !isInsideSign(text, at + part.find.length)) starts.push(at)
    if (starts.length === 0) return refuse('invalid', `"${part.find}" is not in that text`)
    if (starts.length > 1 && part.which === undefined) return refuse('invalid', `"${part.find}" appears ${starts.length} times there. Say which one, such as { "find": ${JSON.stringify(part.find)}, "which": 1 }`)
    const from = starts[(part.which ?? 1) - 1]
    return from === undefined ? refuse('invalid', `"${part.find}" appears only ${starts.length} times there`) : { from, to: from + part.find.length }
  }
  if ('from' in part) {
    if (part.to < part.from || part.to > text.length) return refuse('invalid', `That text has ${text.length} letters`)
    const inside = [part.from, part.to].find((at) => isInsideSign(text, at)), sign = inside === undefined ? undefined : signAround(text, inside)
    return sign === undefined ? { from: part.from, to: part.to } : refuse('invalid', `Position ${inside} is in the middle of one sign, such as an emoji or a letter with its accent. Take ${sign.from} or ${sign.to}`)
  }
  const lines = paragraphsOf(body), sorted = [...part.paragraphs].sort((a, b) => a - b), first = sorted[0] ?? 1, last = sorted.at(-1) ?? 1
  if (last > lines.length) return refuse('invalid', `That text has ${lines.length} paragraphs`)
  if (sorted.some((n, i) => n !== first + i)) return refuse('invalid', 'Those paragraphs are not next to each other. Send one edit for each group')
  const start = (number: number): number => lines.slice(0, number - 1).reduce((sum, p) => sum + paragraphText(p).length + 1, 0)
  return { from: start(first), to: start(last) + paragraphText(lines[last - 1] ?? { name: 'a:p', attributes: {}, children: [] }).length }
}
