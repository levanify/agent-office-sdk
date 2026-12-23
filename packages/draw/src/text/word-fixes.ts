import { american, british, commonSpellings } from './english-spelling.ts'
import { isInsideSign } from './signs.ts'

export const proofLanguages = ['en-US', 'en-GB'] as const
export type ProofLanguage = (typeof proofLanguages)[number]
export interface WordFix {
  readonly from: number
  readonly to: number
  readonly kind: 'spelling' | 'repetition' | 'regional'
  readonly original: string
  readonly replacement: string
}
function capitalized(original: string, replacement: string): string {
  if (original === original.toUpperCase()) return replacement.toUpperCase()
  return /^[A-Z]/.test(original) ? replacement.slice(0, 1).toUpperCase() + replacement.slice(1) : replacement
}
export function* wordFixes(
  text: string,
  span: { readonly from: number; readonly to: number },
  language: ProofLanguage,
): Generator<WordFix> {
  const variants = language === 'en-US' ? american : british
  let previous: { readonly key: string; readonly end: number } | undefined
  for (const word of text.slice(span.from, span.to).matchAll(/[\p{L}\p{N}\p{M}_]+/gu)) {
    const original = word[0],
      key = original.toLowerCase(),
      from = span.from + word.index,
      to = from + original.length
    if (isInsideSign(text, from) || isInsideSign(text, to)) continue
    if (previous?.key === key && /^[a-z]+$/.test(key) && /^[ \t]+$/.test(text.slice(previous.end, from)))
      yield { kind: 'repetition', from: previous.end, to, original: text.slice(previous.end, to), replacement: '' }
    else {
      const corrected = commonSpellings.get(key),
        replacement = corrected ?? variants.get(key)
      if (replacement !== undefined)
        yield {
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
