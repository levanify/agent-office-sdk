import { indexedColours, namedColours } from './format-colours.data.ts'

export type DigitMark = '0' | '#' | '?'
export type Piece =
  | { readonly kind: 'text'; readonly text: string }
  | { readonly kind: 'skip'; readonly like: string }
  | { readonly kind: 'fill'; readonly character: string }
  | { readonly kind: 'digit'; readonly mark: DigitMark }
  | { readonly kind: 'point' }
  | { readonly kind: 'power'; readonly letter: string; readonly plus: boolean }
  | { readonly kind: 'over' }
  | { readonly kind: 'over_fixed'; readonly by: number; readonly text: string }
  | { readonly kind: 'date'; readonly letter: 'y' | 'm' | 'min' | 'd' | 'h' | 's' | 'b'; readonly count: number }
  | { readonly kind: 'elapsed'; readonly letter: 'h' | 'm' | 's'; readonly count: number }
  | { readonly kind: 'split_second'; readonly count: number }
  | { readonly kind: 'half_day'; readonly am: string; readonly pm: string }
  | { readonly kind: 'value' }
  | { readonly kind: 'general' }
export interface Condition { readonly compare: '<' | '<=' | '>' | '>=' | '=' | '<>'; readonly value: number }
export interface Section {
  readonly kind: 'number' | 'scientific' | 'fraction' | 'date' | 'general' | 'text' | 'system_date' | 'system_time'
  readonly pieces: readonly Piece[]
  readonly colour: string | undefined
  readonly condition: Condition | undefined
  readonly grouped: boolean
  readonly shift: number
  readonly language: number | undefined
}
export interface FormatCode { readonly sections: readonly Section[]; readonly conditional: boolean }

type About = Pick<Section, 'colour' | 'condition' | 'language'> & { readonly system: 'system_date' | 'system_time' | undefined }
type Loose = Piece | { readonly kind: 'comma' } | { readonly kind: 'percent' } | { readonly kind: 'slash' } | { readonly kind: 'literal_digit'; readonly text: string }

export function readFormat(code: string): FormatCode {
  const sections = split(code === '' ? 'General' : code).map(readSection)
  return { sections, conditional: sections.some((s) => s.condition !== undefined) }
}
function split(code: string): readonly string[] {
  const out: string[] = []
  let from = 0, quoted = false, bracket = false
  for (let i = 0; i < code.length; i++) {
    const c = code[i]
    if (quoted) { if (c === '"') quoted = false } else if (c === '"') quoted = true
    else if (c === '\\' || c === '_' || c === '*') i++
    else if (c === '[') bracket = true
    else if (c === ']') bracket = false
    else if (c === ';' && !bracket) { out.push(code.slice(from, i)); from = i + 1 }
  }
  return [...out, code.slice(from)]
}
function readSection(text: string): Section {
  const { loose, about } = readPieces(text), kind = about.system ?? kindOf(loose)
  const shared = { colour: about.colour, condition: about.condition, language: about.language }
  if (kind === 'date') return { ...shared, kind, pieces: datePieces(loose), grouped: false, shift: 0 }
  const { pieces, grouped, shift } = numberPieces(loose, kind === 'fraction')
  return { ...shared, kind, pieces, grouped, shift }
}
const kindOf = (loose: readonly Loose[]): Section['kind'] => {
  const has = (kind: Loose['kind']): boolean => loose.some((p) => p.kind === kind)
  if (has('date') || has('elapsed') || has('half_day')) return 'date'
  if (has('general')) return 'general'
  if (has('value')) return 'text'
  if (has('power')) return 'scientific'
  const slash = loose.findIndex((p) => p.kind === 'slash')
  if (slash > 0 && loose.slice(0, slash).some((p) => p.kind === 'digit') && loose.slice(slash).some((p) => p.kind === 'digit' || p.kind === 'literal_digit')) return 'fraction'
  return 'number'
}

function readPieces(text: string): { readonly loose: readonly Loose[]; readonly about: About } {
  const out: Loose[] = []
  let about: About = { colour: undefined, condition: undefined, language: undefined, system: undefined }
  let i = 0
  while (i < text.length) {
    const rest = text.slice(i), c = text.charAt(i), lower = c.toLowerCase()
    if (c === '"') { const end = text.indexOf('"', i + 1), to = end < 0 ? text.length : end; out.push({ kind: 'text', text: text.slice(i + 1, to) }); i = to + 1; continue }
    if (c === '\\') { out.push({ kind: 'text', text: text.charAt(i + 1) }); i += 2; continue }
    if (c === '_') { out.push({ kind: 'skip', like: text.charAt(i + 1) }); i += 2; continue }
    if (c === '*') { out.push({ kind: 'fill', character: text.charAt(i + 1) }); i += 2; continue }
    if (c === '[') { const end = text.indexOf(']', i), to = end < 0 ? text.length : end; const found = bracketed(text.slice(i + 1, to)); if ('kind' in found) out.push(found); else about = { ...about, ...found }; i = to + 1; continue }
    if (/^general/i.test(rest)) { out.push({ kind: 'general' }); i += 7; continue }
    const half = /^(am\/pm|a\/p)/i.exec(rest)?.[0]
    if (half !== undefined) { const [am = '', pm = ''] = half.split('/'); out.push({ kind: 'half_day', am: half.length > 3 ? 'AM' : am, pm: half.length > 3 ? 'PM' : pm }); i += half.length; continue }
    const power = /^[eE][+-](?=[0#?]|[^0-9])/.exec(rest)?.[0]
    if (power !== undefined) { out.push({ kind: 'power', letter: c, plus: power[1] === '+' }); i += 2; continue }
    if (lower === 'y' || lower === 'm' || lower === 'd' || lower === 'h' || lower === 's' || lower === 'b') {
      let count = 1
      while (text.charAt(i + count).toLowerCase() === lower) count++
      out.push({ kind: 'date', letter: lower, count }); i += count; continue
    }
    if (lower === 'e') { out.push({ kind: 'date', letter: 'y', count: 4 }); i++; while (text.charAt(i).toLowerCase() === 'e') i++; continue }
    i++
    if (c === '0' || c === '#' || c === '?') out.push({ kind: 'digit', mark: c })
    else if (c === '.') out.push({ kind: 'point' })
    else if (c === ',') out.push({ kind: 'comma' })
    else if (c === '%') out.push({ kind: 'percent' })
    else if (c === '/') out.push({ kind: 'slash' })
    else if (c === '@') out.push({ kind: 'value' })
    else if (c >= '1' && c <= '9') out.push({ kind: 'literal_digit', text: c })
    else out.push({ kind: 'text', text: c })
  }
  return { loose: out, about }
}
function bracketed(inside: string): Loose | Partial<About> {
  if (inside.startsWith('$')) {
    const dash = inside.indexOf('-'), symbol = inside.slice(1, dash < 0 ? undefined : dash), tail = dash < 0 ? '' : inside.slice(dash + 1)
    if (symbol !== '') return { kind: 'text', text: symbol }
    if (/^f800$|^x-sysdate$/i.test(tail)) return { system: 'system_date' }
    if (/^f400$|^x-systime$/i.test(tail)) return { system: 'system_time' }
    return /^[0-9a-f]+$/i.test(tail) ? { language: Number.parseInt(tail, 16) & 0xffff } : {}
  }
  const elapsed = /^(h+|m+|s+)$/i.exec(inside)?.[0].toLowerCase()
  if (elapsed !== undefined) return { kind: 'elapsed', letter: elapsed.startsWith('h') ? 'h' : elapsed.startsWith('m') ? 'm' : 's', count: elapsed.length }
  const condition = /^\s*(<=|>=|<>|<|>|=)\s*(-?[\d.]+(?:e[+-]?\d+)?)\s*$/i.exec(inside)
  if (condition !== null) return { condition: { compare: compareOf(condition[1]), value: Number(condition[2]) } }
  const numbered = /^colou?r\s*(\d+)$/i.exec(inside), colour = numbered === null ? namedColours.get(inside.toLowerCase()) : indexedColours[Number(numbered[1]) + 7]
  return colour === undefined ? {} : { colour }
}
const compareOf = (sign: string | undefined): Condition['compare'] => (sign === '<' || sign === '<=' || sign === '>' || sign === '>=' || sign === '<>' ? sign : '=')

function datePieces(loose: readonly Loose[]): readonly Piece[] {
  const out: Piece[] = [], counted = new Set(loose.flatMap((p) => (p.kind === 'elapsed' ? [p.letter] : [])))
  const near = (at: number, step: number): string | undefined => {
    for (let i = at + step; i >= 0 && i < loose.length; i += step) { const p = loose[i]; if (p?.kind === 'date' || p?.kind === 'elapsed') return p.letter }
    return undefined
  }
  for (let i = 0; i < loose.length; i++) {
    const p = loose[i]
    if (p === undefined) continue
    if (p.kind === 'date' && (p.letter === 'h' || p.letter === 's') && counted.has(p.letter)) { out.push({ kind: 'elapsed', letter: p.letter, count: p.count }); continue }
    if (p.kind === 'date' && p.letter === 'm' && p.count <= 2 && (near(i, -1) === 'h' || near(i, 1) === 's' || (near(i, -1) === 's' && near(i, 1) !== 'd' && near(i, 1) !== 'y'))) { out.push({ ...p, letter: 'min' }); continue }
    if (p.kind === 'point') {
      let count = 0
      for (let next = loose[i + 1]; next?.kind === 'digit' && next.mark === '0'; next = loose[i + 1 + count]) count++
      if (count > 0) { out.push({ kind: 'split_second', count }); i += count; continue }
    }
    out.push(asWritten(p))
  }
  return out
}
const asWritten = (p: Loose): Piece =>
  p.kind === 'comma' ? { kind: 'text', text: ',' }
  : p.kind === 'percent' ? { kind: 'text', text: '%' }
  : p.kind === 'slash' ? { kind: 'text', text: '/' }
  : p.kind === 'literal_digit' ? { kind: 'text', text: p.text }
  : p

function numberPieces(loose: readonly Loose[], fraction: boolean): { readonly pieces: readonly Piece[]; readonly grouped: boolean; readonly shift: number } {
  const digits = loose.flatMap((p, i) => (p.kind === 'digit' ? [i] : [])), point = loose.findIndex((p) => p.kind === 'point'), power = loose.findIndex((p) => p.kind === 'power')
  const firstDigit = digits[0] ?? loose.length, lastWhole = digits.filter((i) => (point < 0 || i < point) && (power < 0 || i < power)).at(-1) ?? -1
  const pieces: Piece[] = []
  let grouped = false, shift = 0, over = false
  for (let i = 0; i < loose.length; i++) {
    const p = loose[i]
    if (p === undefined) continue
    if (p.kind === 'comma') { if (i > firstDigit && i < lastWhole) grouped = true; else if (i > firstDigit) shift -= 3; else pieces.push({ kind: 'text', text: ',' }); continue }
    if (p.kind === 'percent') { shift += 2; pieces.push({ kind: 'text', text: '%' }); continue }
    if (p.kind === 'slash' && fraction && !over) {
      over = true
      const fixed = fixedBelow(loose, i + 1)
      if (fixed === undefined) pieces.push({ kind: 'over' })
      else { pieces.push({ kind: 'over_fixed', by: Number(fixed.text), text: fixed.text }); i = fixed.last }
      continue
    }
    pieces.push(asWritten(p))
  }
  return { pieces, grouped, shift }
}
function fixedBelow(loose: readonly Loose[], from: number): { readonly text: string; readonly last: number } | undefined {
  let text = '', i = from
  for (; ; i++) {
    const p = loose[i]
    if (p?.kind === 'literal_digit') text += p.text
    else if (p?.kind === 'digit' && p.mark === '0' && text !== '') text += '0'
    else break
  }
  return text === '' ? undefined : { text, last: i - 1 }
}
