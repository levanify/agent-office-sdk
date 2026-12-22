import { isInsideSign } from '@office/draw'
import { bytesOfText, child, flagAt, type Element } from '@office/ooxml'
import { anchorOf } from './address.ts'
import type { DeckReader } from './deck.ts'
import { contentMark } from './encoding.ts'
import { american, british, commonSpellings } from './english-spelling.ts'
import { searchBodies } from './search-bodies.ts'
import type { SlideEntry } from './slides.ts'
import { bodyText, paragraphsOf, runSettings, runsOf, type Stretch } from './text-body.ts'

export const proofLanguages = ['en-US', 'en-GB'] as const
export type ProofLanguage = (typeof proofLanguages)[number]
export interface Correction extends Stretch {
  readonly replacement: string
}
export interface ProofSelection {
  readonly at: string
  readonly language: ProofLanguage
  readonly was: string
  readonly fixes: readonly Correction[]
}
export interface Suggestion extends Correction {
  readonly language: ProofLanguage
  readonly was: string
  readonly original: string
  readonly kind: 'spelling' | 'repetition' | 'regional'
}
export const textMark = (text: string) => contentMark(bytesOfText(text))

export function editableWords(body: Element): readonly Stretch[] {
  const parts: Stretch[] = []
  let offset = 0
  for (const paragraph of paragraphsOf(body)) {
    const settings = child(child(paragraph, 'a:pPr'), 'a:defRPr')
    for (const run of runsOf(paragraph)) {
      const own = runSettings(run.element)
      const lang = own?.attributes['lang'] ?? settings?.attributes['lang']
      const from = offset
      offset += run.text.length
      if (
        run.kind !== 'run' ||
        (lang !== undefined && !/^en(?:-|$)/i.test(lang)) ||
        (flagAt(own, 'noProof') ?? flagAt(settings, 'noProof')) === true ||
        child(own, 'a:hlinkClick') ||
        child(own, 'a:hlinkMouseOver')
      )
        continue
      const last = parts.at(-1)
      if (last?.to === from) parts.pop()
      parts.push({ from: last?.to === from ? last.from : from, to: offset })
    }
    offset++
  }
  return parts
}

function capitalized(original: string, replacement: string) {
  if (original === original.toUpperCase()) return replacement.toUpperCase()
  return /^[A-Z]/.test(original) ? replacement.slice(0, 1).toUpperCase() + replacement.slice(1) : replacement
}

function* suggestions(body: Element, language: ProofLanguage): Generator<Suggestion> {
  const text = bodyText(body),
    was = textMark(text)
  const variants = language === 'en-US' ? american : british
  for (const span of editableWords(body)) {
    let previous: { readonly key: string; readonly end: number } | undefined
    const part = text.slice(span.from, span.to)
    for (const word of part.matchAll(/[\p{L}\p{N}\p{M}_]+/gu)) {
      const original = word[0],
        key = original.toLowerCase()
      const from = span.from + word.index,
        to = from + original.length
      if (isInsideSign(text, from) || isInsideSign(text, to)) continue
      const repeated =
        previous && previous.key === key && /^[a-z]+$/.test(key) && /^[ \t]+$/.test(text.slice(previous.end, from))
      if (previous && repeated)
        yield {
          language,
          was,
          kind: 'repetition',
          from: previous.end,
          to,
          original: text.slice(previous.end, to),
          replacement: '',
        }
      else {
        const corrected = commonSpellings.get(key),
          replacement = corrected ?? variants.get(key)
        if (replacement !== undefined)
          yield {
            language,
            was,
            kind: corrected === undefined ? 'regional' : 'spelling',
            from,
            to,
            original,
            replacement: capitalized(original, replacement),
          }
      }
      previous = { key, end: to }
    }
  }
}

export function* proofing(deck: DeckReader, slides: readonly SlideEntry[], language: ProofLanguage) {
  for (const slide of slides)
    for (const scope of searchBodies(deck, slide, false)) {
      if (scope.kind === 'notes') continue
      const id = anchorOf(scope.found)
      for (const fix of suggestions(scope.body, language)) {
        const place = deck.addressOf(id)
        if (place !== undefined) yield { id, place, fix }
      }
    }
}
