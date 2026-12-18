const reach = 64
function lettersOf(text: string): Intl.Segments { return new Intl.Segmenter(undefined, { granularity: 'grapheme' }).segment(text) }
export function letterAfter(text: string, at: number): number {
  if (at >= text.length) return text.length
  const from = Math.max(0, at - reach), found = lettersOf(text.slice(from, at + reach)).containing(at - from)
  return found === undefined ? at + 1 : Math.max(at + 1, from + found.index + found.segment.length)
}
export function letterBefore(text: string, at: number): number {
  if (at <= 0) return 0
  const from = Math.max(0, at - reach), found = lettersOf(text.slice(from, at + reach)).containing(at - 1 - from)
  return found === undefined ? at - 1 : from + found.index
}
const onePicture = /[\p{Extended_Pictographic}\p{Regional_Indicator}\u20E3]|^\r\n$/u, lastMark = /.\p{Variation_Selector}$|.$/su
export function markBefore(text: string, at: number): number {
  const from = letterBefore(text, at), letter = text.slice(from, at)
  return onePicture.test(letter) ? from : from + Math.max(0, letter.search(lastMark))
}
export function wholeLetter(text: string, at: number): number {
  if (at <= 0 || at >= text.length || (text.charCodeAt(at) < 0x300 && text.charCodeAt(at - 1) < 0x300)) return Math.max(0, Math.min(text.length, at))
  const start = letterBefore(text, at), end = letterAfter(text, start)
  return end === at ? at : start
}
interface Word { readonly from: number; readonly to: number; readonly letters: boolean }
function wordsIn(text: string): readonly Word[] {
  const out: Word[] = []
  for (const { segment, index, isWordLike } of new Intl.Segmenter(undefined, { granularity: 'word' }).segment(text)) {
    const last = out.at(-1), letters = isWordLike === true || /^[\p{L}\p{N}_]/u.test(segment), joins = last !== undefined && !last.letters && !letters && /^\s+$/.test(segment) === /^\s+$/.test(text.slice(last.from, last.to))
    if (joins) out.splice(-1, 1, { ...last, to: index + segment.length }); else out.push({ from: index, to: index + segment.length, letters })
  }
  return out
}
const isSpace = (text: string, word: Word): boolean => /^\s/.test(text.slice(word.from, word.to))
export function wordAfter(text: string, at: number, stops: 'end' | 'start'): number {
  const words = wordsIn(text)
  if (stops === 'end') return words.find((w) => w.to > at && !isSpace(text, w))?.to ?? text.length
  return words.find((w) => w.from > at && !isSpace(text, w))?.from ?? text.length
}
export const wordBefore = (text: string, at: number): number => wordsIn(text).findLast((w) => w.from < at && !isSpace(text, w))?.from ?? 0
export function wordAround(text: string, at: number): { readonly from: number; readonly to: number } {
  const words = wordsIn(text), here = words.find((w) => at >= w.from && at < w.to), before = words.find((w) => w.to === at), word = here === undefined || (!here.letters && before?.letters === true) ? before ?? here : here
  return word === undefined ? { from: at, to: at } : { from: word.from, to: word.to }
}
