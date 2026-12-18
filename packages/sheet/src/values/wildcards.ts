const special = /[.*+?^${}()|[\]\\]/
export const hasWildcard = (text: string): boolean => /[*?~]/.test(text)
export interface Like { readonly test: (text: string) => boolean; readonly search: (text: string) => number }

function piecesOf(pattern: string): readonly { readonly source: string; readonly length: number }[] {
  const pieces: { readonly source: string; readonly length: number }[] = []
  let source = '', length = 0
  for (let i = 0; i < pattern.length; i++) {
    const c = pattern[i] ?? '', next = pattern[i + 1], escaped = c === '~' && next !== undefined
    if (escaped) i++
    if (c === '*') { pieces.push({ source, length }); source = ''; length = 0; continue }
    const literal = escaped ? next : c
    source += c === '?' ? '[\\s\\S]' : special.test(literal) ? `\\${literal}` : literal
    length++
  }
  return [...pieces, { source, length }]
}
export function wildcard(pattern: string, where: 'whole' | 'inside' = 'whole'): Like {
  const all = piecesOf(pattern), [first, ...later] = all, last = later.at(-1), between = later.slice(0, -1).filter((p) => p.length > 0).map((p) => new RegExp(p.source, 'i'))
  const starts = new RegExp(where === 'whole' ? `^${first?.source ?? ''}${last === undefined ? '$' : ''}` : first?.source ?? '', 'i'), ends = where === 'whole' ? new RegExp(`^${last?.source ?? ''}$`, 'i') : new RegExp(last?.source ?? '', 'i')
  const search = (text: string): number => {
    const begins = starts.exec(text)
    if (begins === null) return -1
    let at = begins.index + (first?.length ?? 0)
    for (const piece of between) { const found = piece.exec(text.slice(at)); if (found === null) return -1; at += found.index + found[0].length }
    if (last === undefined || last.length === 0) return begins.index
    return where === 'inside' ? ends.test(text.slice(at)) ? begins.index : -1 : text.length - last.length >= at && ends.test(text.slice(text.length - last.length)) ? begins.index : -1
  }
  return { search, test: (text) => search(text) >= 0 }
}
