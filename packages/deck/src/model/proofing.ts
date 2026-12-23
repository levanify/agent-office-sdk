import { wordFixes, type ProofLanguage, type WordFix } from '@office/draw'
import { bytesOfText, child, flagAt, type Element } from '@office/ooxml'
import { anchorOf } from './address.ts'
import type { DeckReader } from './deck.ts'
import { contentMark } from './encoding.ts'
import { searchBodies } from './search-bodies.ts'
import type { SlideEntry } from './slides.ts'
import { bodyText, paragraphsOf, runSettings, runsOf, type Stretch } from './text-body.ts'

export interface Correction extends Stretch {
  readonly replacement: string
}
export interface ProofSelection {
  readonly at: string
  readonly language: ProofLanguage
  readonly was: string
  readonly fixes: readonly Correction[]
}
export interface Suggestion extends WordFix {
  readonly language: ProofLanguage
  readonly was: string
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

function* suggestions(body: Element, language: ProofLanguage): Generator<Suggestion> {
  const text = bodyText(body),
    was = textMark(text)
  for (const span of editableWords(body))
    for (const fix of wordFixes(text, span, language)) yield { language, was, ...fix }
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
