import { readSpot, type Spot as Address } from '../model/address.ts'
import { commonFunctions, functionHelp } from './function-help.data.ts'

export interface Word { readonly kind: 'reference' | 'function' | 'text' | 'number' | 'open' | 'close' | 'comma' | 'name' | 'mark' | 'space' | 'error'; readonly start: number; readonly end: number; readonly text: string }
export interface Help { readonly name: string; readonly inputs: readonly string[]; readonly says: string }

export function wordsIn(formula: string): readonly Word[] {
  const sheet = "(?:'(?:[^']|'')+'!|[\\w.\\u0080-\\uffff]+(?::[\\w.\\u0080-\\uffff]+)?!)?", cell = '\\$?[A-Za-z]{1,3}\\$?\\d{1,7}'
  const next = new RegExp([
    '(\\s+)', '("(?:[^"]|"")*"?)', '(#[A-Z/0!?]+)',
    `(${sheet}(?:${cell}(?::${cell})?|\\$?[A-Za-z]{1,3}:\\$?[A-Za-z]{1,3}|\\$?\\d{1,7}:\\$?\\d{1,7})(?![\\w.(\\[\\u0080-\\uffff]))`,
    '((?:\\d+\\.?\\d*|\\.\\d+)(?:[eE][+-]?\\d+)?)', '([A-Za-z_\\\\\\u0080-\\uffff][\\w.\\\\\\u0080-\\uffff]*(?=\\())', "((?:'(?:[^']|'')*'?!?|[A-Za-z_\\\\\\u0080-\\uffff][\\w.!\\\\\\u0080-\\uffff]*)(?:\\[[^\\]]*\\]?\\]?)?)", '([({])', '([)}])', '([,;])', '(.)',
  ].join('|'), 'gy')
  const kinds = ['space', 'text', 'error', 'reference', 'number', 'function', 'name', 'open', 'close', 'comma', 'mark'] as const, words: Word[] = []
  if (!/^[=+-]/.test(formula)) return words
  for (let m = next.exec(formula); m !== null && m[0] !== ''; m = next.exec(formula)) {
    const found = m, kind = kinds.find((_, i) => found[i + 1] !== undefined) ?? 'mark', start = found.index
    words.push({ kind: kind === 'reference' && readSpot(found[0]) === undefined ? 'name' : kind, start, end: start + found[0].length, text: found[0] })
  }
  return words
}
export interface Outlined { readonly address: Address; readonly colour: number; readonly start: number; readonly end: number }
const plain = (text: string): string => text.replaceAll('$', '').toLowerCase()
export function referencesInText(words: readonly Word[]): readonly Outlined[] {
  const seen = new Map<string, number>(), found: Outlined[] = []
  for (const word of words) {
    const address = word.kind === 'reference' ? readSpot(word.text) : undefined
    if (address === undefined) continue
    const colour = seen.get(plain(word.text)) ?? seen.size
    seen.set(plain(word.text), colour)
    found.push({ address, colour, start: word.start, end: word.end })
  }
  return found
}
export const helpOf = (name: string): Help | undefined => { const found = Object.entries(functionHelp).find(([n]) => n === name.toUpperCase()); return found === undefined ? undefined : { name: found[0], inputs: found[1][0] === '' ? [] : found[1][0].split(', '), says: found[1][1] } }

export function callAt(words: readonly Word[], caret: number): { readonly help: Help; readonly input: number } | undefined {
  let open: readonly { readonly name: string | undefined; readonly input: number }[] = []
  for (const [i, word] of words.entries()) {
    if (word.start >= caret) break
    const before = words[i - 1]
    if (word.kind === 'open') open = [...open, { name: before?.kind === 'function' ? before.text : undefined, input: 0 }]
    else if (word.kind === 'close' && word.end <= caret) open = open.slice(0, -1)
    else if (word.kind === 'comma') open = open.map((call, n) => (n === open.length - 1 ? { ...call, input: call.input + 1 } : call))
  }
  for (const call of [...open].reverse()) { const help = call.name === undefined ? undefined : helpOf(call.name); if (help !== undefined) return { help, input: call.input } }
  return undefined
}
export function inputNow({ help, input }: { readonly help: Help; readonly input: number }): number {
  const repeats = help.inputs.findIndex((name) => name === '...')
  return repeats < 0 || input < repeats ? input : repeats
}
export function bracketsAt(words: readonly Word[], caret: number): readonly [Word, Word] | undefined {
  const at = words.findIndex((w) => (w.kind === 'open' || w.kind === 'close') && (w.end === caret || w.start === caret)), one = words[at]
  if (one === undefined) return undefined
  const sign = one.kind === 'open' ? 1 : -1
  let deep = 0
  for (let i = at; i >= 0 && i < words.length; i += sign) {
    const word = words[i]
    if (word?.kind === 'open') deep += sign; else if (word?.kind === 'close') deep -= sign
    if (word !== undefined && deep === 0) return sign > 0 ? [one, word] : [word, one]
  }
  return undefined
}
export interface Suggestion { readonly text: string; readonly says: string; readonly kind: 'function' | 'name' }
export function suggestionsAt(words: readonly Word[], caret: number, names: readonly string[]): { readonly start: number; readonly end: number; readonly list: readonly Suggestion[] } | undefined {
  const word = words.find((w) => w.end === caret && (w.kind === 'name' || w.kind === 'function')), start = word?.text.toUpperCase()
  if (word === undefined || start === undefined || /[!']/.test(start)) return undefined
  const rank = (name: string): number => { const at = commonFunctions.findIndex((n) => n === name); return name === start ? -1 : at < 0 ? commonFunctions.length : at }
  const functions = Object.entries(functionHelp).filter(([name]) => name.startsWith(start)).sort(([a], [b]) => rank(a) - rank(b)).map(([text, [, says]]): Suggestion => ({ text, says, kind: 'function' }))
  const list = [...functions, ...names.filter((name) => name.toUpperCase().startsWith(start) && (start.includes('[') || !name.includes('['))).map((text): Suggestion => ({ text, says: text.includes('[') ? 'A column of this table' : 'A name in this file', kind: 'name' }))].slice(0, 8)
  return list.length === 0 || list.length === 1 && list[0]?.kind === 'name' && list[0].text === word.text ? undefined : { start: word.start, end: word.end, list }
}
function turnCell(part: string): string {
  const m = /^(\$?)([A-Za-z]{1,3})(\$?)(\d+)$/.exec(part)
  if (m === null) return /^\$?[A-Za-z]+$|^\$?\d+$/.test(part) ? (part.startsWith('$') ? part.slice(1) : `$${part}`) : part
  const [, column = '', letters = '', row = '', number = ''] = m
  return column === '' && row === '' ? `$${letters}$${number}` : column !== '' && row !== '' ? `${letters}$${number}` : column === '' ? `$${letters}${number}` : `${letters}${number}`
}
function turnReference(text: string): string {
  const mark = text.lastIndexOf('!') + 1, [from = '', to] = text.slice(mark).split(':'), next = turnCell(from)
  if (to === undefined) return text.slice(0, mark) + next
  const like = (other: string): string => { const letters = /[A-Za-z]+/.exec(other)?.[0] ?? '', row = /\d+/.exec(other)?.[0] ?? ''; return `${letters === '' ? '' : `${/^\$[A-Za-z]/.test(next) ? '$' : ''}${letters}`}${row === '' ? '' : `${/\$\d/.test(next) ? '$' : ''}${row}`}` }
  return `${text.slice(0, mark)}${next}:${like(to)}`
}
export function turnFixed(formula: string, from: number, to: number): { readonly start: number; readonly end: number; readonly text: string } | undefined {
  const hit = wordsIn(formula).filter((w) => w.kind === 'reference' && (from === to ? w.start <= from && w.end >= from : w.start < to && w.end > from)), chosen = from === to ? hit.slice(-1) : hit, first = chosen[0], last = chosen.at(-1)
  if (first === undefined || last === undefined) return undefined
  let text = '', at = first.start
  for (const word of chosen) { text += formula.slice(at, word.start) + turnReference(word.text); at = word.end }
  return { start: first.start, end: last.end, text }
}
export function closedBrackets(formula: string): string {
  if (!formula.startsWith('=')) return formula
  const words = wordsIn(formula), last = words.at(-1), quotes = last?.kind === 'text' && (last.text.length === 1 || !last.text.endsWith('"')) ? '"' : ''
  const open = words.reduce((n, w) => n + (w.text === '(' ? 1 : w.text === ')' ? -1 : 0), 0)
  return open > 0 && open < 20 ? formula + quotes + ')'.repeat(open) : formula + quotes
}
