const goesOn = /^[\p{Script=Inherited}\p{Emoji_Modifier}]/u, isPicture = /^\p{Extended_Pictographic}/u, flagLetter = /^\p{Regional_Indicator}/u, lineEnds = ['\n', '\v', '\t', '\r'] as const
const low = /^[\uDC00-\uDFFF]/, high = /[\uD800-\uDBFF]$/

export function isInsideSign(text: string, at: number): boolean {
  if (at <= 0 || at >= text.length) return false
  const next = text.slice(at, at + 2), last = text.slice(at - 1, at)
  if (low.test(next) && high.test(last)) return true
  if (goesOn.test(next)) return !lineEnds.some((c) => c === last)
  if (last === '\u200D') return isPicture.test(next)
  let flags = 0
  if (flagLetter.test(next)) while (flagLetter.test(text.slice(at - 2 * flags - 2, at - 2 * flags))) flags++
  return flags % 2 === 1
}
export function signAround(text: string, at: number): { readonly from: number; readonly to: number } {
  let from = at, to = at
  while (isInsideSign(text, from)) from--
  while (isInsideSign(text, to)) to++
  return { from, to }
}
