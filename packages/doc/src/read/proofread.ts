import { isRefusal, refuse, type Refusal, type Role } from '@office/core'
import type { Element } from '@office/ooxml'
import { z } from 'zod'
import { writeSpot } from '../model/address.ts'
import type { DocReader } from '../model/doc.ts'
import { markOf, textOffset } from '../model/ids.ts'
import { language as languageTag } from '../model/proof-language.ts'
import { At, offsetIn, paragraphAt, stretchOf, type Stretch } from '../model/targets.ts'
import { changes } from './for-role.ts'

const Range = z.strictObject({ from: z.int().nonnegative(), to: z.int().nonnegative() })
const Query = z.strictObject({ at: At, language: z.string().regex(languageTag), selection: Range.optional() })
const Types = z.enum(['spelling', 'grammar'])
const Advice = z.array(
  Range.extend({
    kind: Types,
    replacement: z
      .string()
      .max(2_000)
      .refine((text) => text.isWellFormed() && !/[\p{Cc}\uFFFC\uFFFE\uFFFF]/u.test(text)),
  }),
)
interface Passage {
  readonly language: string
  readonly text: string
}
export interface ProofreadAsk {
  readonly what: 'proofread'
  readonly role: Role
  readonly revision: number
  readonly query: z.infer<typeof Query>
  readonly provider: (part: Passage) => unknown
}
interface Fix {
  readonly kind: z.infer<typeof Types>
  readonly language: string
  readonly from: number
  readonly to: number
  readonly edit: { readonly edit: 'setText'; readonly at: string; readonly text: string }
}
export interface Proof {
  readonly revision: number
  readonly fixes: readonly Fix[]
}
interface Span {
  readonly language: string
  readonly from: number
  readonly to: number
}

export function proofSpans(
  doc: DocReader,
  paragraph: Element,
  language: string,
  range: Stretch = { from: 0, to: doc.inline(paragraph).text.length },
): readonly Span[] {
  const spans: Span[] = []
  let previous: Span | undefined
  for (const piece of doc.inline(paragraph).pieces) {
    if (piece.from >= range.to) break
    if (piece.to <= range.from) continue
    if (
      piece.kind !== 'text' ||
      piece.run === undefined ||
      piece.deleted !== undefined ||
      piece.inserted !== undefined ||
      piece.field !== undefined ||
      piece.link !== undefined ||
      piece.controls.length > 0
    ) {
      previous = undefined
      continue
    }
    const look = doc.formatting.run(piece.run, paragraph),
      tag = look.language ?? language
    if (look.hidden || tag === 'x-none') {
      previous = undefined
      continue
    }
    const from = Math.max(range.from, piece.from),
      to = Math.min(range.to, piece.to)
    if (previous?.language === tag && previous.to === from) {
      previous = { ...previous, to }
      spans[spans.length - 1] = previous
    } else {
      previous = { language: tag, from, to }
      spans.push(previous)
    }
  }
  return spans
}

export function proofread(doc: DocReader, { role, revision, query, provider }: ProofreadAsk): Proof | Refusal {
  if (!changes(role)) return refuse('not_allowed', 'Only editors can request corrections')
  const parsed = Query.safeParse(query)
  if (!parsed.success || !Number.isSafeInteger(revision) || revision < 0)
    return refuse('invalid', 'Choose a paragraph, proofing language and current revision')
  if (typeof provider !== 'function') return refuse('unsupported', 'No proofing provider is available')
  const target = paragraphAt(doc, parsed.data.at)
  if (isRefusal(target)) return target
  if (
    doc.storyOf(target.id)?.path !== doc.main ||
    target.spot.words !== undefined ||
    target.spot.drawing !== undefined ||
    target.spot.inside !== undefined
  )
    return refuse('invalid', 'Name a body paragraph and supply the selection separately')
  const { text } = doc.inline(target.element),
    range = stretchOf(text, parsed.data.selection)
  if (isRefusal(range)) return range
  const spans = proofSpans(doc, target.element, parsed.data.language, range)
  const fixes: Fix[] = [],
    was = markOf(text)
  for (const span of spans) {
    const excerpt = text.slice(span.from, span.to),
      answer = provider({ language: span.language, text: excerpt })
    if (!Array.isArray(answer) || answer.length > 100 - fixes.length)
      return refuse('invalid', 'Supply at most 100 corrections per paragraph')
    const result = Advice.safeParse(answer)
    if (!result.success) return refuse('invalid', 'Supply plain spelling or grammar corrections')
    for (const fix of result.data) {
      if (
        fix.from >= fix.to ||
        isRefusal(offsetIn(excerpt, fix.from)) ||
        isRefusal(offsetIn(excerpt, fix.to)) ||
        excerpt.slice(fix.from, fix.to) === fix.replacement
      )
        return refuse('invalid', 'A correction must change complete characters within its language range')
      const from = span.from + fix.from,
        to = span.from + fix.to
      const at = writeSpot({ block: target.id, words: { from: textOffset(from), to: textOffset(to), was } })
      fixes.push({
        kind: fix.kind,
        language: span.language,
        from,
        to,
        edit: { edit: 'setText', at, text: fix.replacement },
      })
    }
  }
  return { revision, fixes }
}
