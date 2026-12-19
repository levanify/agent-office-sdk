export interface TextPart { readonly place: string; readonly text: string }
const longest = 4_000, again = 200
const blankBefore = (text: string, from: number, to: number): number => { for (let at = to; at > from; at--) if (/\s/.test(text[at - 1] ?? '')) return at; return to }
const isSplit = (text: string, at: number): boolean => /[\uDC00-\uDFFF]/.test(text[at] ?? '') && /[\uD800-\uDBFF]/.test(text[at - 1] ?? '')
export function partsOf(text: string, place: string): readonly TextPart[] {
  const out: TextPart[] = []
  let from = 0
  while (out.length === 0 || from < text.length) {
    const cut = from + longest >= text.length ? text.length : blankBefore(text, from + longest / 2, from + longest), to = isSplit(text, cut) ? cut - 1 : cut
    out.push({ place: out.length === 0 ? place : `${place}/part-${out.length + 1}`, text: text.slice(from, to) })
    if (to === text.length) break
    const next = blankBefore(text, to - 2 * again, to - again)
    from = isSplit(text, next) ? next - 1 : next
  }
  return out
}
